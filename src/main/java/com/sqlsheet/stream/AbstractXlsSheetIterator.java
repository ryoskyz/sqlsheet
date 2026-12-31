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

import org.apache.poi.ss.usermodel.DateUtil;

import java.net.URL;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Map;

/** Base class for streaming Excel worksheet row iterators. */
@SuppressWarnings("IterableAndIterator") // Preserved for public caller compatibility
public abstract class AbstractXlsSheetIterator implements Iterable<Object>, Iterator<Object> {

    private URL fileName;
    private String sheetName;
    private List<CellValueHolder> columns = new ArrayList<>();
    private Map<Long, List<CellValueHolder>> rowValues = new HashMap<>();

    // Counter includes columns row
    private Long currentSheetRowIndex = 0L;
    private Long currentIteratorRowIndex = 0L;

    /**
     * @param fileName The file to postConstruct
     * @param sheetName The sheet name
     * @throws SQLException if any problem
     */
    public AbstractXlsSheetIterator(URL fileName, String sheetName) throws SQLException {
        this.setFileName(fileName);
        this.setSheetName(sheetName);
        postConstruct();
    }

    /** Initializes the underlying workbook reader after construction. */
    protected abstract void postConstruct() throws SQLException;

    /** Advances the underlying reader to populate the next batch of rows. */
    protected abstract void processNextRecords() throws SQLException;

    /** Releases underlying workbook and stream resources. */
    protected abstract void onClose() throws SQLException;

    @Override
    public Iterator<Object> iterator() {
        return this;
    }

    @Override
    public boolean hasNext() {
        return getRowValues().get(getCurrentIteratorRowIndex() + 1) != null;
    }

    @Override
    public Object next() {
        try {
            getRowValues().remove(getCurrentIteratorRowIndex());
            setCurrentIteratorRowIndex(getCurrentIteratorRowIndex() + 1);
            // Fill current row
            processNextRecords();
            if (getRowValues().get(getCurrentIteratorRowIndex() + 1L) == null) {
                processNextRecords();
            }
        } catch (SQLException e) {
            throw new RuntimeException(e.getMessage(), e);
        }
        return getRowValues().get(getCurrentIteratorRowIndex());
    }

    /** Adds a parsed cell value to the current sheet row buffer. */
    void addCurrentRowValue(CellValueHolder cellValue) {
        getRowValues().computeIfAbsent(getCurrentSheetRowIndex(), k -> new ArrayList<>());
        getRowValues().get(getCurrentSheetRowIndex()).add(cellValue);
    }

    /** Returns the cell value at {@code column} for the current row, or an empty holder. */
    CellValueHolder getCurrentRowValue(int column) {
        CellValueHolder result = new CellValueHolder();
        if (getRowValues().get(getCurrentIteratorRowIndex()) != null
                && column < getRowValues().get(getCurrentIteratorRowIndex()).size()) {
            result = getRowValues().get(getCurrentIteratorRowIndex()).get(column);
        }
        return result;
    }

    /** Returns the cell value at {@code column} for the next row, or an empty holder. */
    CellValueHolder getNextRowValue(int column) {
        CellValueHolder result = new CellValueHolder();
        if (getRowValues().get(getCurrentIteratorRowIndex() + 1) != null
                && column < getRowValues().get(getCurrentIteratorRowIndex() + 1).size()) {
            result = getRowValues().get(getCurrentIteratorRowIndex() + 1).get(column);
        }
        return result;
    }

    @Override
    public void remove() {
        // nothing
    }

    /** Converts an Excel numeric date serial into a {@link Date} when formatted as a date. */
    Date convertDateValue(double value, int formatIndex, String formatString) {
        // Get the built in format, if there is one
        if (DateUtil.isADateFormat(formatIndex, formatString) && DateUtil.isValidExcelDate(value)) {
            return DateUtil.getJavaDate(value, false);
        }
        return null;
    }

    /** Returns the URL of the workbook being streamed. */
    protected URL getFileName() {
        return fileName;
    }

    /** Sets the URL of the workbook being streamed. */
    protected void setFileName(URL fileName) {
        this.fileName = fileName;
    }

    /** Returns the name of the worksheet being streamed. */
    protected String getSheetName() {
        return sheetName;
    }

    /** Sets the name of the worksheet being streamed. */
    protected void setSheetName(String sheetName) {
        this.sheetName = sheetName;
    }

    /** Returns the parsed header column holders. */
    protected List<CellValueHolder> getColumns() {
        return columns;
    }

    /** Sets the parsed header column holders. */
    protected void setColumns(List<CellValueHolder> columns) {
        this.columns = columns;
    }

    /** Returns buffered row values keyed by 0-based row index. */
    protected Map<Long, List<CellValueHolder>> getRowValues() {
        return rowValues;
    }

    /** Sets the buffered row values map. */
    protected void setRowValues(Map<Long, List<CellValueHolder>> rowValues) {
        this.rowValues = rowValues;
    }

    /** Returns the current row index read from the sheet. */
    protected Long getCurrentSheetRowIndex() {
        return currentSheetRowIndex;
    }

    /** Sets the current row index read from the sheet. */
    protected void setCurrentSheetRowIndex(Long currentSheetRowIndex) {
        this.currentSheetRowIndex = currentSheetRowIndex;
    }

    /** Returns the current row index exposed by the iterator. */
    protected Long getCurrentIteratorRowIndex() {
        return currentIteratorRowIndex;
    }

    /** Sets the current row index exposed by the iterator. */
    protected void setCurrentIteratorRowIndex(Long currentIteratorRowIndex) {
        this.currentIteratorRowIndex = currentIteratorRowIndex;
    }

    /** Holds the typed value extracted from a single streamed worksheet cell. */
    static class CellValueHolder {
        /** Cell value when interpreted as text. */
        String stringValue;
        /** Cell value when interpreted as a number. */
        Double doubleValue;
        /** Cell value when interpreted as a date. */
        Date dateValue;
        /** Cell value when interpreted as a boolean. */
        Boolean booleanValue;
        /** {@code true} when the source cell is blank, missing, or an error cell. */
        boolean blank;

        @Override
        public String toString() {
            return "CellValueHolder{"
                    + "stringValue='"
                    + stringValue
                    + '\''
                    + ", doubleValue="
                    + doubleValue
                    + ", dateValue="
                    + dateValue
                    + '}';
        }

        /** Returns the runtime Java class corresponding to the populated cell value. */
        @SuppressWarnings("JavaUtilDate") // Public cell value contract uses java.util.Date
        public Class<?> getType() {
            if (this.dateValue != null) {
                return dateValue.getClass();
            }
            if (this.doubleValue != null) {
                return doubleValue.getClass();
            }
            if (this.stringValue != null) {
                return stringValue.getClass();
            }
            return Object.class;
        }
    }
}
