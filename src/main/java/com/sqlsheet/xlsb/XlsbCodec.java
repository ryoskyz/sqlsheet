/*
 * Copyright 2026 sqlsheet contributors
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
package com.sqlsheet.xlsb;

import com.sqlsheet.stream.StreamingRowSource;
import java.io.IOException;
import java.io.InputStream;
import java.util.HashMap;
import java.util.Locale;
import java.util.Map;
import org.apache.poi.UnsupportedFileFormatException;
import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.ExcelNumberFormat;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.binary.XSSFBSharedStringsTable;
import org.apache.poi.xssf.binary.XSSFBSheetHandler;
import org.apache.poi.xssf.binary.XSSFBStylesTable;
import org.apache.poi.xssf.eventusermodel.XSSFBReader;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.xml.sax.SAXException;

/**
 * Read-only loader for Excel Binary Workbook ({@code .xlsb} / BIFF12) files using Apache POI's event-based
 * {@link XSSFBReader} API.
 *
 * <p>
 * Apache POI does not provide a writer for {@code .xlsb}; connections backed by this codec are always opened strictly
 * read-only.
 */
public final class XlsbCodec {

    /** File extension for Excel Binary Workbook ({@code .xlsb}) files. */
    public static final String XLSB_EXTENSION = ".xlsb";

    private XlsbCodec() {
        // utility class
    }

    /**
     * Checks whether the given filename, path, or URI string has a {@code .xlsb} extension (case-insensitive).
     *
     * @param name filename, path, or URI string
     * @return {@code true} if it ends with {@code .xlsb}
     */
    public static boolean isXlsbFileName(String name) {
        return name != null && name.toLowerCase(Locale.ROOT).endsWith(XLSB_EXTENSION);
    }

    /** Opens an {@code .xlsb} binary workbook as a low-memory {@link StreamingRowSource}. */
    public static StreamingRowSource openRowStream(InputStream inputStream) throws IOException {
        return XlsbRowStream.open(inputStream);
    }

    /**
     * Reads an {@code .xlsb} binary workbook stream into an in-memory read-only {@link Workbook}.
     *
     * @param inputStream input stream containing the {@code .xlsb} archive
     * @return populated {@link Workbook}
     * @throws IOException if the archive is invalid or cannot be parsed
     */
    public static Workbook readToWorkbook(InputStream inputStream) throws IOException {
        if (inputStream == null) {
            throw new IllegalArgumentException("inputStream must not be null");
        }
        XSSFWorkbook workbook = new XSSFWorkbook();
        try (OPCPackage pkg = OPCPackage.open(inputStream)) {
            XSSFBReader reader = new XSSFBReader(pkg);
            XSSFBSharedStringsTable sharedStrings = new XSSFBSharedStringsTable(pkg);
            XSSFBStylesTable styles = reader.getXSSFBStylesTable();
            DataFormat dataFormat = workbook.createDataFormat();
            Map<String, CellStyle> dateStyleCache = new HashMap<>();

            XSSFBReader.SheetIterator sheets = reader.getSheetIterator();
            while (sheets.hasNext()) {
                try (InputStream sheetStream = sheets.next()) {
                    Sheet sheet = workbook.createSheet(sheets.getSheetName());
                    WorkbookSheetHandler handler =
                            new WorkbookSheetHandler(sheet, workbook, dataFormat, dateStyleCache);
                    XSSFBSheetHandler sheetHandler =
                            new XSSFBSheetHandler(
                                    sheetStream, styles, null, sharedStrings, handler, false);
                    sheetHandler.parse();
                }
            }
            return workbook;
        } catch (OpenXML4JException | SAXException | UnsupportedFileFormatException e) {
            workbook.close();
            throw new IOException("Failed to read XLSB workbook: " + e.getMessage(), e);
        } catch (IOException | RuntimeException e) {
            workbook.close();
            throw e;
        }
    }

    /** Package-private sheet contents handler populating a POI {@link Workbook} from XLSB events. */
    static final class WorkbookSheetHandler
            implements XSSFBSheetHandler.XSSFBSheetContentsHandler {
        private final Sheet sheet;
        private final Workbook workbook;
        private final DataFormat dataFormat;
        private final Map<String, CellStyle> dateStyleCache;
        private Row currentRow;

        /** Creates a handler targeting the given sheet and shared workbook style cache. */
        WorkbookSheetHandler(
                Sheet sheet,
                Workbook workbook,
                DataFormat dataFormat,
                Map<String, CellStyle> dateStyleCache) {
            this.sheet = sheet;
            this.workbook = workbook;
            this.dataFormat = dataFormat;
            this.dateStyleCache = dateStyleCache;
        }

        private Cell createCell(String cellRef) {
            if (currentRow == null || cellRef == null) {
                return null;
            }
            CellReference ref = new CellReference(cellRef);
            return currentRow.createCell(ref.getCol());
        }

        @Override
        public void startRow(int rowNum) {
            currentRow = sheet.createRow(rowNum);
        }

        @Override
        public void endRow(int rowNum) {
            currentRow = null;
        }

        @Override
        public void stringCell(String cellRef, String value, Comment comment) {
            Cell cell = createCell(cellRef);
            if (cell != null && value != null) {
                cell.setCellValue(value);
            }
        }

        @Override
        public void doubleCell(
                String cellRef,
                double value,
                Comment comment,
                ExcelNumberFormat numberFormat) {
            Cell cell = createCell(cellRef);
            if (cell == null) {
                return;
            }
            cell.setCellValue(value);
            if (numberFormat != null
                    && DateUtil.isADateFormat(numberFormat.getIdx(), numberFormat.getFormat())) {
                String fmt = numberFormat.getFormat();
                String key = fmt != null && !fmt.isEmpty() ? fmt : "yyyy-mm-dd";
                CellStyle style = dateStyleCache.computeIfAbsent(key, k -> {
                    CellStyle s = workbook.createCellStyle();
                    s.setDataFormat(dataFormat.getFormat(k));
                    return s;
                });
                cell.setCellStyle(style);
            }
        }

        @Override
        public void booleanCell(String cellRef, boolean value, Comment comment) {
            Cell cell = createCell(cellRef);
            if (cell != null) {
                cell.setCellValue(value);
            }
        }

        @Override
        public void errorCell(String cellRef, FormulaError error, Comment comment) {
            Cell cell = createCell(cellRef);
            if (cell != null && error != null) {
                cell.setCellErrorValue(error.getCode());
            }
        }

        @Override
        public void headerFooter(String text, boolean isHeader, String tagName) {
            // headers and footers are not exposed via JDBC
        }

        @Override
        public void endSheet() {
            currentRow = null;
        }
    }
}
