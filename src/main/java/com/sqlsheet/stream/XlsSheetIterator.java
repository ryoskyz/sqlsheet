/*
 * Copyright 2012 sqlsheet.googlecode.com
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except in compliance with
 * the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License is distributed on
 * an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied. See the License for the
 * specific language governing permissions and limitations under the License.
 */
package com.sqlsheet.stream;

import com.sqlsheet.XlsDriver;
import org.apache.poi.hssf.eventusermodel.FormatTrackingHSSFListener;
import org.apache.poi.hssf.eventusermodel.HSSFListener;
import org.apache.poi.hssf.eventusermodel.HSSFRequest;
import org.apache.poi.hssf.eventusermodel.HSSFUserException;
import org.apache.poi.hssf.eventusermodel.MissingRecordAwareHSSFListener;
import org.apache.poi.hssf.eventusermodel.dummyrecord.LastCellOfRowDummyRecord;
import org.apache.poi.hssf.eventusermodel.dummyrecord.MissingCellDummyRecord;
import org.apache.poi.hssf.record.BOFRecord;
import org.apache.poi.hssf.record.BlankRecord;
import org.apache.poi.hssf.record.BoolErrRecord;
import org.apache.poi.hssf.record.BoundSheetRecord;
import org.apache.poi.hssf.record.CellValueRecordInterface;
import org.apache.poi.hssf.record.FormulaRecord;
import org.apache.poi.hssf.record.LabelRecord;
import org.apache.poi.hssf.record.LabelSSTRecord;
import org.apache.poi.hssf.record.NumberRecord;
import org.apache.poi.hssf.record.RKRecord;
import org.apache.poi.hssf.record.Record;
import org.apache.poi.hssf.record.RecordFactoryInputStream;
import org.apache.poi.hssf.record.SSTRecord;
import org.apache.poi.hssf.record.StringRecord;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;

import java.io.IOException;
import java.io.InputStream;
import java.net.URL;
import java.sql.SQLException;
import java.util.ArrayList;

/**
 * Streaming iterator over XLS files Derived from:
 * http://svn.apache.org/repos/asf/poi/trunk/src/examples/src/org/apache/poi/hssf/eventusermodel/examples/XLS2CSVmra.java
 */
public class XlsSheetIterator extends AbstractXlsSheetIterator implements HSSFListener {

    /** Underlying POI HSSF filesystem. */
    POIFSFileSystem fileSystem;
    /** Whether the parser is currently inside the requested sheet. */
    boolean inRequiredSheet;
    /** Record stream feeding HSSF event listener callbacks. */
    RecordFactoryInputStream recordStream;
    /** Exposed HSSFRequest subclass allowing manual record dispatch. */
    PublicMorozoffHSSFRequest requestPublic;
    /** Index of the last processed row. */
    int lastRowNumber;
    /** Index of the last processed column. */
    int lastColumnNumber;
    /** Listener tracking Excel number/date formatting records. */
    FormatTrackingHSSFListener formatListener;
    /**
     * So we known which sheet we're on
     */
    int sheetIndex;

    /** Shared string table record for the workbook. */
    SSTRecord sstRecord;
    /** Bound sheet records ordered by BOF offset. */
    BoundSheetRecord[] orderedBSRs;
    /** Bound sheet records collected before ordering. */
    ArrayList<BoundSheetRecord> boundSheetRecords;
    /** Row index of the next string formula result record. */
    int nextRow;
    /** Column index of the next string formula result record. */
    int nextColumn;
    /** Whether the next StringRecord provides a cached formula result. */
    boolean outputNextStringRecord;

    /** Creates a streaming iterator for an HSSF ({@code .xls}) worksheet. */
    public XlsSheetIterator(URL filename, String sheetName) throws SQLException {
        super(filename, sheetName);
    }

    /**
     * Initiates the processing - position stream to the right sheet - extracts columns - extracts first row
     */
    @Override
    public void postConstruct() throws SQLException {
        try {
            boundSheetRecords = new ArrayList<>();
            sheetIndex = -1;
            inRequiredSheet = false;

            try (InputStream stream = XlsDriver.openAllowedStream(getFileName())) {
                fileSystem = new POIFSFileSystem(stream);
            }
            recordStream =
                    new RecordFactoryInputStream(
                            fileSystem.getRoot().createDocumentInputStream("Workbook"), false);
            MissingRecordAwareHSSFListener listener = new MissingRecordAwareHSSFListener(this);
            formatListener = new FormatTrackingHSSFListener(listener);
            requestPublic = new PublicMorozoffHSSFRequest();
            requestPublic.addListenerForAllRecords(formatListener);

            // Process each record as they come in till we get to the right sheet
            while (!inRequiredSheet) {
                Record r = recordStream.nextRecord();
                if (r == null) {
                    break;
                }
                try {
                    short userCode = requestPublic.processRecord(r);
                    if (userCode != 0) {
                        break;
                    }

                } catch (HSSFUserException e) {
                    throw new RuntimeException(e.getMessage(), e);
                }
            }
            // Flush rows counter
            setCurrentSheetRowIndex(0L);
            // Fill current row
            processNextRecords();
        } catch (IOException e) {
            throw new SQLException(e.getMessage(), e);
        }
    }

    /**
     * Process few records to get current and maybe few next rows loaded into memory
     */
    @Override
    protected void processNextRecords() throws SQLException {
        Long nextRowIndex = getCurrentSheetRowIndex() + 2L;
        while (inRequiredSheet && !getCurrentSheetRowIndex().equals(nextRowIndex)) {
            Record r = recordStream.nextRecord();
            if (r == null) {
                break;
            }
            try {
                short userCode = requestPublic.processRecord(r);
                if (userCode != 0) {
                    break;
                }
            } catch (HSSFUserException e) {
                throw new SQLException(e.getMessage(), e);
            }
        }
    }

    /**
     * Main HSSFListener method, processes events
     */
    @SuppressWarnings("PMD.NPathComplexity")
    @Override
    public void processRecord(Record record) {
        int thisRow = -1;
        int thisColumn = -1;
        CellValueHolder thisCellValue = new CellValueHolder();

        switch (record.getSid()) {
            case BoundSheetRecord.sid:
                boundSheetRecords.add((BoundSheetRecord) record);
                break;
            case BOFRecord.sid:
                BOFRecord br = (BOFRecord) record;
                if (br.getType() == BOFRecord.TYPE_WORKSHEET) {
                    // Output the worksheet name
                    // Works by ordering the BSRs by the location of
                    // their BOFRecords, and then knowing that we
                    // postConstruct BOFRecords in byte offset order
                    sheetIndex++;
                    if (orderedBSRs == null) {
                        orderedBSRs = BoundSheetRecord.orderByBofPosition(boundSheetRecords);
                    }
                    String quotedSheetName = "\"" + orderedBSRs[sheetIndex].getSheetname() + "\"";
                    inRequiredSheet =
                            getSheetName().equalsIgnoreCase(orderedBSRs[sheetIndex].getSheetname())
                                    || quotedSheetName.equalsIgnoreCase(getSheetName());
                }
                break;

            case SSTRecord.sid:
                sstRecord = (SSTRecord) record;
                break;

            case BlankRecord.sid:
                BlankRecord brec = (BlankRecord) record;

                thisRow = brec.getRow();
                thisColumn = brec.getColumn();
                thisCellValue.stringValue = "";
                thisCellValue.blank = true;
                break;
            case BoolErrRecord.sid:
                BoolErrRecord berec = (BoolErrRecord) record;
                thisRow = berec.getRow();
                thisColumn = berec.getColumn();
                if (berec.isBoolean()) {
                    boolean boolVal = berec.getBooleanValue();
                    thisCellValue.booleanValue = boolVal;
                    thisCellValue.stringValue = Boolean.toString(boolVal);
                } else {
                    thisCellValue.stringValue = "";
                    thisCellValue.blank = true;
                }
                break;
            case FormulaRecord.sid:
                FormulaRecord frec = (FormulaRecord) record;
                thisRow = frec.getRow();
                thisColumn = frec.getColumn();
                if (Double.isNaN(frec.getValue())) {
                    // Formula result is a string stored in the next record
                    outputNextStringRecord = true;
                    nextRow = frec.getRow();
                    nextColumn = frec.getColumn();
                } else {
                    thisCellValue.stringValue = formatListener.formatNumberDateCell(frec);
                    thisCellValue.doubleValue = frec.getValue();
                    thisCellValue.dateValue =
                            convertDateValue(
                                    frec.getValue(),
                                    formatListener.getFormatIndex(frec),
                                    formatListener.getFormatString(frec));
                }
                break;
            case StringRecord.sid:
                if (outputNextStringRecord) {
                    // String for formula
                    StringRecord srec = (StringRecord) record;
                    thisCellValue.stringValue = srec.getString();
                    thisRow = nextRow;
                    thisColumn = nextColumn;
                    outputNextStringRecord = false;
                }
                break;

            case LabelRecord.sid:
                LabelRecord lrec = (LabelRecord) record;
                thisRow = lrec.getRow();
                thisColumn = lrec.getColumn();
                thisCellValue.stringValue = lrec.getValue();
                break;
            case LabelSSTRecord.sid:
                LabelSSTRecord lsrec = (LabelSSTRecord) record;
                thisRow = lsrec.getRow();
                thisColumn = lsrec.getColumn();
                if (sstRecord == null) {
                    thisCellValue.stringValue =
                            '"' + "(No SST Record, can't identify string)" + '"';
                } else {
                    thisCellValue.stringValue = sstRecord.getString(lsrec.getSSTIndex()).toString();
                }
                break;
            case NumberRecord.sid:
                NumberRecord numrec = (NumberRecord) record;
                thisRow = numrec.getRow();
                thisColumn = numrec.getColumn();
                populateNumericCell(thisCellValue, numrec, numrec.getValue());
                break;
            case RKRecord.sid:
                RKRecord rkrec = (RKRecord) record;
                thisRow = rkrec.getRow();
                thisColumn = rkrec.getColumn();
                NumberRecord rkAsNumber = new NumberRecord();
                rkAsNumber.setRow(thisRow);
                rkAsNumber.setColumn((short) thisColumn);
                rkAsNumber.setXFIndex(rkrec.getXFIndex());
                rkAsNumber.setValue(rkrec.getRKNumber());
                populateNumericCell(thisCellValue, rkAsNumber, rkAsNumber.getValue());
                break;
            default:
                break;
        }
        // Handle new row
        if (thisRow != -1 && thisRow != lastRowNumber) {
            lastColumnNumber = -1;
        }
        // Handle missing column
        if (record instanceof MissingCellDummyRecord) {
            MissingCellDummyRecord mc = (MissingCellDummyRecord) record;
            thisRow = mc.getRow();
            thisColumn = mc.getColumn();
            thisCellValue.stringValue = "";
            thisCellValue.blank = true;
        }
        // If we got something to print out, do so
        if (thisCellValue.stringValue != null) {
            // If we are on the first row - fill column names
            if (getCurrentSheetRowIndex().equals(0L) && inRequiredSheet) {
                getColumns().add(thisCellValue);
            } else if (inRequiredSheet) {
                addCurrentRowValue(thisCellValue);
            }
        }
        // Update column and row count
        if (thisRow > -1) {
            lastRowNumber = thisRow;
        }
        if (thisColumn > -1) {
            lastColumnNumber = thisColumn;
        }
        // Handle end of row
        if (record instanceof LastCellOfRowDummyRecord) {
            // We're onto a new row
            lastColumnNumber = -1;
            // End the row
            setCurrentSheetRowIndex(getCurrentSheetRowIndex() + 1);
        }
    }

    private void populateNumericCell(
            CellValueHolder target, CellValueRecordInterface rec, double numericValue) {
        target.stringValue = formatListener.formatNumberDateCell(rec);
        target.doubleValue = numericValue;
        target.dateValue =
                convertDateValue(
                        numericValue,
                        formatListener.getFormatIndex(rec),
                        formatListener.getFormatString(rec));
    }

    @Override
    protected void onClose() throws SQLException {
        try {
            if (fileSystem != null) {
                fileSystem.close();
                fileSystem = null;
            }
        } catch (IOException e) {
            throw new SQLException(e.getMessage(), e);
        }
    }

    /** Subclass exposing {@link HSSFRequest#processRecord(Record)} to the iterator. */
    static class PublicMorozoffHSSFRequest extends HSSFRequest {
        @Override
        public short processRecord(Record rec) throws HSSFUserException {
            return super.processRecord(rec);
        }
    }

    /** Returns the last row number encountered in the current sheet. */
    public int getLastRowNumber() {
        return lastRowNumber;
    }

    /** Returns the last column number encountered in the current sheet. */
    public int getLastColumnNumber() {
        return lastColumnNumber;
    }
}
