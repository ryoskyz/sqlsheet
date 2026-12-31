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

import com.sqlsheet.XlsDriver;
import com.sqlsheet.vfs.VfsSupport;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.ByteBuffer;
import java.nio.ByteOrder;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.Arrays;
import java.util.UUID;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Unit and JDBC integration tests for read-only Excel Binary Workbook ({@code .xlsb}) support. */
public class XlsbCodecTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static void writeRecord(ByteArrayOutputStream out, int id, byte[] payload) {
        if (id < 0x80) {
            out.write(id);
        } else {
            out.write((id & 0x7F) | 0x80);
            out.write((id >> 7) & 0x7F);
        }
        int len = payload.length;
        while (true) {
            int b = len & 0x7F;
            len >>>= 7;
            if (len != 0) {
                out.write(b | 0x80);
            } else {
                out.write(b);
                break;
            }
        }
        out.write(payload, 0, payload.length);
    }

    private static byte[] xlWideString(String s) {
        byte[] utf16 = s.getBytes(StandardCharsets.UTF_16LE);
        ByteBuffer buf = ByteBuffer.allocate(4 + utf16.length).order(ByteOrder.LITTLE_ENDIAN);
        buf.putInt(s.length());
        buf.put(utf16);
        return buf.array();
    }

    /** Builds a minimal valid {@code .xlsb} workbook for tests. */
    public static byte[] buildSampleXlsbBytes() throws IOException {
        String contentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\""
                + " ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"bin\" ContentType=\"application/octet-stream\"/>"
                + "<Override PartName=\"/xl/workbook.bin\""
                + " ContentType=\"application/vnd.ms-excel.sheet.binary.macroEnabled.main\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet1.bin\""
                + " ContentType=\"application/vnd.ms-excel.worksheet\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet2.bin\""
                + " ContentType=\"application/vnd.ms-excel.worksheet\"/>"
                + "<Override PartName=\"/xl/sharedStrings.bin\""
                + " ContentType=\"application/vnd.ms-excel.sharedStrings\"/>"
                + "<Override PartName=\"/xl/styles.bin\""
                + " ContentType=\"application/vnd.ms-excel.styles\"/>"
                + "</Types>";

        String rootRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\""
                + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\""
                + " Target=\"xl/workbook.bin\"/>"
                + "</Relationships>";

        String wbRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\""
                + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\""
                + " Target=\"worksheets/sheet1.bin\"/>"
                + "<Relationship Id=\"rId4\""
                + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\""
                + " Target=\"worksheets/sheet2.bin\"/>"
                + "<Relationship Id=\"rId2\""
                + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\""
                + " Target=\"sharedStrings.bin\"/>"
                + "<Relationship Id=\"rId3\""
                + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\""
                + " Target=\"styles.bin\"/>"
                + "</Relationships>";

        // xl/workbook.bin
        ByteArrayOutputStream wb = new ByteArrayOutputStream();
        writeBundleSh(wb, 1, "rId1", "Data");
        writeBundleSh(wb, 2, "rId4", "Errors");

        // xl/sharedStrings.bin
        String[] strings = {"NUM", "DT", "FLAG", "TXT"};
        ByteArrayOutputStream sst = new ByteArrayOutputStream();
        ByteBuffer sstHdr = ByteBuffer.allocate(8).order(ByteOrder.LITTLE_ENDIAN);
        sstHdr.putInt(strings.length);
        sstHdr.putInt(strings.length);
        writeRecord(sst, 159, sstHdr.array()); // BrtBeginSst
        for (String str : strings) {
            byte[] ws = xlWideString(str);
            ByteBuffer item = ByteBuffer.allocate(1 + ws.length).order(ByteOrder.LITTLE_ENDIAN);
            item.put((byte) 0); // no rich/phonetic flags
            item.put(ws);
            writeRecord(sst, 19, item.array()); // BrtSstItem
        }
        writeRecord(sst, 160, new byte[0]); // BrtEndSst

        // xl/styles.bin
        ByteArrayOutputStream styles = new ByteArrayOutputStream();
        writeRecord(styles, 615, ByteBuffer.allocate(4).order(ByteOrder.LITTLE_ENDIAN).putInt(1).array());
        byte[] fmtStr = xlWideString("yyyy-mm-dd");
        ByteBuffer fmt = ByteBuffer.allocate(2 + fmtStr.length).order(ByteOrder.LITTLE_ENDIAN);
        fmt.putShort((short) 164);
        fmt.put(fmtStr);
        writeRecord(styles, 44, fmt.array()); // BrtFmt
        writeRecord(styles, 616, new byte[0]); // BrtEndFmts
        writeRecord(styles, 617, ByteBuffer.allocate(4).order(ByteOrder.LITTLE_ENDIAN).putInt(2).array());
        ByteBuffer xf0 = ByteBuffer.allocate(16).order(ByteOrder.LITTLE_ENDIAN);
        xf0.putShort((short) 0); // ixfeParent
        xf0.putShort((short) 0); // iFmt General
        writeRecord(styles, 47, xf0.array()); // BrtXf 0
        ByteBuffer xf1 = ByteBuffer.allocate(16).order(ByteOrder.LITTLE_ENDIAN);
        xf1.putShort((short) 0);
        xf1.putShort((short) 164); // custom date format
        writeRecord(styles, 47, xf1.array()); // BrtXf 1
        writeRecord(styles, 618, new byte[0]); // BrtEndCellXFs

        // xl/worksheets/sheet1.bin
        ByteArrayOutputStream sh = new ByteArrayOutputStream();
        writeRecord(sh, 145, new byte[0]); // BrtBeginSheetData

        // Row 0: headers (shared strings)
        writeRowHdr(sh, 0);
        for (int c = 0; c < strings.length; c++) {
            writeIsst(sh, c, 0, c);
        }

        // Row 1: numeric, date, bool(true), inline string, blank (first data row profiled by SQLSheet metadata)
        writeRowHdr(sh, 1);
        writeReal(sh, 0, 0, 42.5);
        double excelDate = DateUtil.getExcelDate(LocalDate.of(2026, 1, 15).atStartOfDay());
        writeReal(sh, 1, 1, excelDate);
        writeBool(sh, 2, 0, true);
        writeInlineStr(sh, 3, 0, "inline-日本語");
        writeRecord(sh, 1, ByteBuffer.allocate(8).order(ByteOrder.LITTLE_ENDIAN).putInt(4).putInt(0).array());

        // Row 2: negative decimal and bool(false)
        writeRowHdr(sh, 2);
        writeReal(sh, 0, 0, -10.25);
        writeBool(sh, 2, 0, false);

        writeRecord(sh, 146, new byte[0]); // BrtEndSheetData

        // xl/worksheets/sheet2.bin (multi-sheet + error cell coverage)
        ByteArrayOutputStream sh2 = new ByteArrayOutputStream();
        writeRecord(sh2, 145, new byte[0]);
        writeRowHdr(sh2, 0);
        writeError(sh2, 0, 0, FormulaError.DIV0.getCode());
        writeRecord(sh2, 146, new byte[0]);

        ByteArrayOutputStream zipOut = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(zipOut, StandardCharsets.UTF_8)) {
            putEntry(zos, "[Content_Types].xml", contentTypes.getBytes(StandardCharsets.UTF_8));
            putEntry(zos, "_rels/.rels", rootRels.getBytes(StandardCharsets.UTF_8));
            putEntry(zos, "xl/_rels/workbook.bin.rels", wbRels.getBytes(StandardCharsets.UTF_8));
            putEntry(zos, "xl/workbook.bin", wb.toByteArray());
            putEntry(zos, "xl/sharedStrings.bin", sst.toByteArray());
            putEntry(zos, "xl/styles.bin", styles.toByteArray());
            putEntry(zos, "xl/worksheets/sheet1.bin", sh.toByteArray());
            putEntry(zos, "xl/worksheets/sheet2.bin", sh2.toByteArray());
        }
        return zipOut.toByteArray();
    }

    private static void writeBundleSh(ByteArrayOutputStream out, int tabId, String relIdStr, String nameStr) {
        byte[] relId = xlWideString(relIdStr);
        byte[] shName = xlWideString(nameStr);
        ByteBuffer bsh = ByteBuffer.allocate(8 + relId.length + shName.length).order(ByteOrder.LITTLE_ENDIAN);
        bsh.putInt(0);
        bsh.putInt(tabId);
        bsh.put(relId);
        bsh.put(shName);
        writeRecord(out, 156, bsh.array());
    }

    private static void writeRowHdr(ByteArrayOutputStream out, int rowNum) {
        writeRecord(out, 0, ByteBuffer.allocate(25).order(ByteOrder.LITTLE_ENDIAN).putInt(rowNum).array());
    }

    private static void writeIsst(ByteArrayOutputStream out, int col, int styleIdx, int isst) {
        ByteBuffer b = ByteBuffer.allocate(12).order(ByteOrder.LITTLE_ENDIAN);
        b.putInt(col).putInt(styleIdx).putInt(isst);
        writeRecord(out, 7, b.array());
    }

    private static void writeReal(ByteArrayOutputStream out, int col, int styleIdx, double val) {
        ByteBuffer b = ByteBuffer.allocate(16).order(ByteOrder.LITTLE_ENDIAN);
        b.putInt(col).putInt(styleIdx).putDouble(val);
        writeRecord(out, 5, b.array());
    }

    private static void writeBool(ByteArrayOutputStream out, int col, int styleIdx, boolean val) {
        ByteBuffer b = ByteBuffer.allocate(9).order(ByteOrder.LITTLE_ENDIAN);
        b.putInt(col).putInt(styleIdx).put((byte) (val ? 1 : 0));
        writeRecord(out, 4, b.array());
    }

    private static void writeInlineStr(ByteArrayOutputStream out, int col, int styleIdx, String val) {
        byte[] ws = xlWideString(val);
        ByteBuffer b = ByteBuffer.allocate(8 + ws.length).order(ByteOrder.LITTLE_ENDIAN);
        b.putInt(col).putInt(styleIdx).put(ws);
        writeRecord(out, 6, b.array());
    }

    private static void writeError(ByteArrayOutputStream out, int col, int styleIdx, byte errCode) {
        ByteBuffer b = ByteBuffer.allocate(9).order(ByteOrder.LITTLE_ENDIAN);
        b.putInt(col).putInt(styleIdx).put(errCode);
        writeRecord(out, 3, b.array());
    }

    private static void putEntry(ZipOutputStream zos, String name, byte[] data) throws IOException {
        zos.putNextEntry(new ZipEntry(name));
        zos.write(data);
        zos.closeEntry();
    }

    @Test
    void testIsXlsbFileName() {
        Assertions.assertTrue(XlsbCodec.isXlsbFileName("report.xlsb"));
        Assertions.assertTrue(XlsbCodec.isXlsbFileName("REPORT.XLSB"));
        Assertions.assertFalse(XlsbCodec.isXlsbFileName("report.xlsx"));
        Assertions.assertFalse(XlsbCodec.isXlsbFileName(null));
    }

    @Test
    void testReadToWorkbookParsesTypesAndRejectsInvalidInput() throws Exception {
        Assertions.assertThrows(IllegalArgumentException.class, () -> XlsbCodec.readToWorkbook(null));
        Assertions.assertThrows(
                IOException.class,
                () -> XlsbCodec.readToWorkbook(new ByteArrayInputStream("not-a-zip".getBytes(StandardCharsets.UTF_8))));

        byte[] data = buildSampleXlsbBytes();
        try (Workbook wb = XlsbCodec.readToWorkbook(new ByteArrayInputStream(data))) {
            Sheet sheet = wb.getSheet("Data");
            Assertions.assertNotNull(sheet);
            Row r1 = sheet.getRow(1);
            Assertions.assertEquals(42.5, r1.getCell(0).getNumericCellValue(), 1e-9);
            Assertions.assertTrue(DateUtil.isCellDateFormatted(r1.getCell(1)));
            Assertions.assertTrue(r1.getCell(2).getBooleanCellValue());
            Assertions.assertEquals("inline-日本語", r1.getCell(3).getStringCellValue());

            Row r2 = sheet.getRow(2);
            Assertions.assertEquals(-10.25, r2.getCell(0).getNumericCellValue(), 1e-9);
            Assertions.assertFalse(r2.getCell(2).getBooleanCellValue());

            Sheet errSheet = wb.getSheet("Errors");
            Assertions.assertNotNull(errSheet);
            Assertions.assertEquals(CellType.ERROR, errSheet.getRow(0).getCell(0).getCellType());
            Assertions.assertEquals(
                    FormulaError.DIV0.getCode(), errSheet.getRow(0).getCell(0).getErrorCellValue());
        }
        Assertions.assertThrows(
                IOException.class,
                () -> XlsbCodec.readToWorkbook(
                        new java.io.InputStream() {
                            @Override
                            public int read() throws IOException {
                                throw new IOException("stream failure");
                            }
                        }));

        // Exercise handler edge cases directly (null row/cellRef/value/error, built-in date format, stubs)
        try (Workbook wb = new org.apache.poi.xssf.usermodel.XSSFWorkbook()) {
            Sheet s = wb.createSheet("Edge");
            XlsbCodec.WorkbookSheetHandler h =
                    new XlsbCodec.WorkbookSheetHandler(
                            s, wb, wb.createDataFormat(), new java.util.HashMap<>());
            h.stringCell("A1", "ignored", null);
            h.doubleCell("A1", 1.0, null, null);
            h.booleanCell("A1", true, null);
            h.errorCell("A1", FormulaError.DIV0, null);
            h.startRow(0);
            h.stringCell(null, "ignored", null);
            h.stringCell("A1", null, null);
            h.doubleCell(
                    "B1",
                    46037.0,
                    null,
                    new org.apache.poi.ss.usermodel.ExcelNumberFormat(14, null));
            h.doubleCell(
                    "C1",
                    46037.0,
                    null,
                    new org.apache.poi.ss.usermodel.ExcelNumberFormat(14, ""));
            h.doubleCell(
                    "D1",
                    5.0,
                    null,
                    new org.apache.poi.ss.usermodel.ExcelNumberFormat(0, "General"));
            h.errorCell("E1", null, null);
            h.headerFooter("hdr", true, "odd");
            h.endRow(0);
            h.endSheet();
            Assertions.assertTrue(DateUtil.isCellDateFormatted(s.getRow(0).getCell(1)));
            Assertions.assertTrue(DateUtil.isCellDateFormatted(s.getRow(0).getCell(2)));
            Assertions.assertEquals(5.0, s.getRow(0).getCell(3).getNumericCellValue(), 1e-9);
        }
    }

    @Test
    void testLocalXlsbReadOnlyAndRejectsMutations(@TempDir Path tempDir) throws Exception {
        Path xlsb = tempDir.resolve("sample.xlsb");
        byte[] original = buildSampleXlsbBytes();
        Files.write(xlsb, original);
        String url = "jdbc:xls:" + xlsb.toUri().toASCIIString();

        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(42.5, rs.getDouble(1), 1e-9);
            Assertions.assertEquals(Date.valueOf(LocalDate.of(2026, 1, 15)), rs.getDate(2));
            Assertions.assertTrue(rs.getBoolean(3));
            Assertions.assertEquals("inline-日本語", rs.getString(4));

            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(-10.25, rs.getDouble(1), 1e-9);
            Assertions.assertFalse(rs.getBoolean(3));
            Assertions.assertFalse(rs.next());

            SQLException createEx =
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.executeUpdate("CREATE TABLE T (A INT)"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, createEx.getSQLState());
            Assertions.assertFalse(createEx instanceof SQLFeatureNotSupportedException);

            Assertions.assertThrows(
                    SQLException.class, () -> stmt.execute("DROP TABLE Data"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("INSERT INTO Data (NUM) VALUES (1)"));
            try (PreparedStatement ps = conn.prepareStatement("INSERT INTO Data (NUM) VALUES (?)")) {
                ps.setDouble(1, 1.0);
                Assertions.assertThrows(SQLException.class, ps::execute);
            }
        }

        Assertions.assertTrue(Arrays.equals(original, Files.readAllBytes(xlsb)));

        try (Connection streamConn = DriverManager.getConnection(url + "?readStreaming=true");
                Statement streamStmt = streamConn.createStatement()) {
            try (ResultSet rs = streamStmt.executeQuery("SELECT * FROM Data")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(42.5, rs.getDouble(1), 1e-9);
                while (rs.next()) {
                    rs.getObject(1);
                }
                Assertions.assertFalse(rs.next());
            }
            try (ResultSet errRs = streamStmt.executeQuery("SELECT * FROM \"Errors\"")) {
                while (errRs.next()) {
                    Assertions.assertNull(errRs.getObject(1));
                }
            }
        }
        try (com.sqlsheet.stream.StreamingRowSource src =
                XlsbCodec.openRowStream(new ByteArrayInputStream(original))) {
            var it = src.openSheet("Data");
            while (it.hasNext()) {
                it.next();
            }
            Assertions.assertThrows(java.util.NoSuchElementException.class, it::next);
        }
        SQLException xlsbWsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(url + "?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, xlsbWsEx.getSQLState());
        Assertions.assertFalse(xlsbWsEx instanceof SQLFeatureNotSupportedException);

        Path missing = tempDir.resolve("missing.xlsb");
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection("jdbc:xls:" + missing.toUri().toASCIIString()));
    }

    @Test
    void testVfsXlsbReadOnlyAndZipArchive(@TempDir Path tempDir) throws Exception {
        byte[] data = buildSampleXlsbBytes();
        String ramUri = "ram:///sqlsheet-xlsb-" + UUID.randomUUID() + ".xlsb";
        String ramUrl = "jdbc:xls:" + ramUri;

        Assertions.assertThrows(SQLException.class, () -> DriverManager.getConnection(ramUrl));
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(ramUrl + "?readStreaming=true"));
        SQLException ramWsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(ramUrl + "?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ramWsEx.getSQLState());

        try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
            try (OutputStream out = fileObj.getContent().getOutputStream()) {
                out.write(data);
            }
            try (Connection conn = DriverManager.getConnection(ramUrl);
                    Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
                Assertions.assertTrue(conn.isReadOnly());
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("inline-日本語", rs.getString(4));
                Assertions.assertThrows(
                        SQLException.class,
                        () -> stmt.executeUpdate("CREATE TABLE X (A INT)"));
            }
        } finally {
            try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
                fileObj.delete();
            }
        }

        Path archive = tempDir.resolve("xlsb_book.zip");
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(archive.toFile()))) {
            putEntry(zos, "data.xlsb", data);
        }
        String zipUrl = "jdbc:xls:zip:" + archive.toUri().toASCIIString() + "!/data.xlsb";
        try (Connection conn = DriverManager.getConnection(zipUrl);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(42.5, rs.getDouble(1), 1e-9);
        }
    }
}
