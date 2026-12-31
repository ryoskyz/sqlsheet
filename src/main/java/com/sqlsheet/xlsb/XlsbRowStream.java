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
import com.sqlsheet.stream.XlsRowStream;
import java.io.BufferedInputStream;
import java.io.BufferedOutputStream;
import java.io.DataInputStream;
import java.io.DataOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Date;
import java.sql.SQLException;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Iterator;
import java.util.List;
import java.util.NoSuchElementException;
import org.apache.poi.UnsupportedFileFormatException;
import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.ExcelNumberFormat;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.binary.XSSFBSharedStringsTable;
import org.apache.poi.xssf.binary.XSSFBSheetHandler;
import org.apache.poi.xssf.binary.XSSFBStylesTable;
import org.apache.poi.xssf.eventusermodel.XSSFBReader;
import org.xml.sax.SAXException;

/**
 * Low-memory {@link StreamingRowSource} for Excel Binary Workbooks ({@code .xlsb} / BIFF12).
 *
 * <p>
 * Parses worksheets using Apache POI's event-based {@link XSSFBReader} API into a typed temporary binary row spool (no
 * Java deserialization) and streams rows back one row at a time.
 */
final class XlsbRowStream implements StreamingRowSource {

    private static final byte TAG_NULL = 0;
    private static final byte TAG_DOUBLE = 1;
    private static final byte TAG_DATE = 2;
    private static final byte TAG_BOOLEAN = 3;
    private static final byte TAG_STRING = 4;

    private final Path tempXlsbFile;
    private final List<String> sheetNames;
    private final List<Path> spoolFiles = new ArrayList<>();

    private XlsbRowStream(Path tempXlsbFile, List<String> sheetNames) {
        this.tempXlsbFile = tempXlsbFile;
        this.sheetNames = Collections.unmodifiableList(sheetNames);
    }

    /** Spools an {@code .xlsb} stream to a temporary file and discovers worksheet names. */
    static XlsbRowStream open(InputStream inputStream) throws IOException {
        if (inputStream == null) {
            throw new IllegalArgumentException("inputStream must not be null");
        }
        Path temp = Files.createTempFile("sqlsheet-xlsb-stream-", ".xlsb");
        try {
            try (OutputStream out = Files.newOutputStream(temp)) {
                inputStream.transferTo(out);
            }
            List<String> names = readSheetNames(temp);
            return new XlsbRowStream(temp, names);
        } catch (IOException | RuntimeException e) {
            Files.deleteIfExists(temp);
            throw e;
        }
    }

    private static List<String> readSheetNames(Path xlsbFile) throws IOException {
        List<String> names = new ArrayList<>();
        try (InputStream in = Files.newInputStream(xlsbFile);
                OPCPackage pkg = OPCPackage.open(in)) {
            XSSFBReader reader = new XSSFBReader(pkg);
            XSSFBReader.SheetIterator sheets = reader.getSheetIterator();
            while (sheets.hasNext()) {
                try (InputStream sheetIn = sheets.next()) {
                    if (sheetIn != null) {
                        names.add(sheets.getSheetName());
                    }
                }
            }
            return names;
        } catch (OpenXML4JException | UnsupportedFileFormatException e) {
            throw new IOException("Failed to read XLSB workbook: " + e.getMessage(), e);
        }
    }

    @Override
    public List<String> getSheetNames() {
        return sheetNames;
    }

    @Override
    public Iterator<Object[]> openSheet(String sheetName) throws SQLException, IOException {
        String matched = XlsRowStream.findSheetName(sheetNames, sheetName);
        Path spool = Files.createTempFile("sqlsheet-xlsb-rows-", ".bin");
        spoolFiles.add(spool);
        try (InputStream in = Files.newInputStream(tempXlsbFile);
                OPCPackage pkg = OPCPackage.open(in);
                DataOutputStream dos =
                        new DataOutputStream(new BufferedOutputStream(Files.newOutputStream(spool)))) {
            XSSFBReader reader = new XSSFBReader(pkg);
            XSSFBSharedStringsTable sharedStrings = new XSSFBSharedStringsTable(pkg);
            XSSFBStylesTable styles = reader.getXSSFBStylesTable();
            XSSFBReader.SheetIterator sheets = reader.getSheetIterator();
            while (sheets.hasNext()) {
                try (InputStream sheetStream = sheets.next()) {
                    if (matched.equals(sheets.getSheetName())) {
                        SpoolHandler handler = new SpoolHandler(dos);
                        new XSSFBSheetHandler(
                                sheetStream, styles, null, sharedStrings, handler, false)
                                .parse();
                        break;
                    }
                }
            }
        } catch (OpenXML4JException | SAXException | UnsupportedFileFormatException e) {
            Files.deleteIfExists(spool);
            throw new IOException("Failed to stream XLSB sheet: " + matched, e);
        }
        return new SpoolRowIterator(spool);
    }

    @Override
    public void close() throws IOException {
        for (Path p : spoolFiles) {
            Files.deleteIfExists(p);
        }
        spoolFiles.clear();
        Files.deleteIfExists(tempXlsbFile);
    }

    private static final class SpoolHandler
            implements XSSFBSheetHandler.XSSFBSheetContentsHandler {
        private final DataOutputStream out;
        private final List<Object> rowValues = new ArrayList<>();

        private SpoolHandler(DataOutputStream out) {
            this.out = out;
        }

        private void put(String cellRef, Object value) {
            if (cellRef == null) {
                return;
            }
            int col = new CellReference(cellRef).getCol();
            while (rowValues.size() <= col) {
                rowValues.add(null);
            }
            rowValues.set(col, value);
        }

        @Override
        public void startRow(int rowNum) {
            rowValues.clear();
        }

        @Override
        public void endRow(int rowNum) {
            try {
                out.writeInt(rowValues.size());
                for (Object v : rowValues) {
                    if (v == null) {
                        out.writeByte(TAG_NULL);
                    } else if (v instanceof Double) {
                        out.writeByte(TAG_DOUBLE);
                        out.writeDouble((Double) v);
                    } else if (v instanceof Date) {
                        out.writeByte(TAG_DATE);
                        out.writeLong(((Date) v).getTime());
                    } else if (v instanceof Boolean) {
                        out.writeByte(TAG_BOOLEAN);
                        out.writeBoolean((Boolean) v);
                    } else {
                        out.writeByte(TAG_STRING);
                        out.writeUTF(String.valueOf(v));
                    }
                }
            } catch (IOException e) {
                throw new IllegalStateException("Failed to spool XLSB row", e);
            }
        }

        @Override
        public void stringCell(String cellRef, String value, Comment comment) {
            put(cellRef, value);
        }

        @Override
        public void doubleCell(
                String cellRef,
                double value,
                Comment comment,
                ExcelNumberFormat numberFormat) {
            if (numberFormat != null
                    && DateUtil.isADateFormat(numberFormat.getIdx(), numberFormat.getFormat())) {
                long epochMillis = DateUtil.getLocalDateTime(value)
                        .atZone(ZoneId.systemDefault())
                        .toInstant()
                        .toEpochMilli();
                put(cellRef, new Date(epochMillis));
            } else {
                put(cellRef, Double.valueOf(value));
            }
        }

        @Override
        public void booleanCell(String cellRef, boolean value, Comment comment) {
            put(cellRef, Boolean.valueOf(value));
        }

        @Override
        public void errorCell(String cellRef, FormulaError error, Comment comment) {
            put(cellRef, null);
        }

        @Override
        public void headerFooter(String text, boolean isHeader, String tagName) {
            // ignored
        }

        @Override
        public void endSheet() {
            rowValues.clear();
        }
    }

    private static void closeStream(java.io.Closeable c) {
        try {
            c.close();
        } catch (IOException ignored) {
            // ignore
        }
    }

    private static final class SpoolRowIterator implements Iterator<Object[]> {
        private final DataInputStream in;
        private Object[] pending;
        private boolean done;

        private SpoolRowIterator(Path spool) throws IOException {
            this.in = new DataInputStream(new BufferedInputStream(Files.newInputStream(spool)));
        }

        private void advance() {
            pending = null;
            try {
                int len = in.readInt();
                Object[] row = new Object[len];
                for (int i = 0; i < len; i++) {
                    byte tag = in.readByte();
                    if (tag == TAG_DOUBLE) {
                        row[i] = in.readDouble();
                    } else if (tag == TAG_DATE) {
                        row[i] = new Date(in.readLong());
                    } else if (tag == TAG_BOOLEAN) {
                        row[i] = in.readBoolean();
                    } else if (tag == TAG_STRING) {
                        row[i] = in.readUTF();
                    } else {
                        row[i] = null;
                    }
                }
                pending = row;
            } catch (IOException e) {
                done = true;
                closeStream(in);
            }
        }

        @Override
        public boolean hasNext() {
            if (pending == null && !done) {
                advance();
            }
            return pending != null;
        }

        @Override
        public Object[] next() {
            if (!hasNext()) {
                throw new NoSuchElementException();
            }
            Object[] row = pending;
            pending = null;
            return row;
        }
    }
}
