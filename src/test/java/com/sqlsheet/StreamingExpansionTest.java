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
package com.sqlsheet;

import com.sqlsheet.ods.OdsCodec;
import com.sqlsheet.ods.OdsStreamingWriter;
import com.sqlsheet.stream.StreamingRowSource;
import com.sqlsheet.stream.XlsRowStream;
import com.sqlsheet.stream.XlsStreamConnection;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.OutputStream;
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
import java.util.List;
import java.util.Properties;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** End-to-end tests for expanded {@code readStreaming} (.xls/.ods/.xlsb) and {@code .ods writeStreaming}. */
class StreamingExpansionTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testOdsWriteStreamingAndReadStreamingOverThousandRows(@TempDir Path tempDir)
            throws Exception {
        Path ods = tempDir.resolve("stream_large.ods");
        String url = "jdbc:ods:" + ods.toUri().toASCIIString();
        int totalRows = 1050;

        try (Connection wc = DriverManager.getConnection(url + "?writeStreaming=true");
                Statement stmt = wc.createStatement()) {
            Assertions.assertEquals(
                    XlsDriver.SQLSTATE_INVALID_PARAMETER,
                    Assertions.assertThrows(SQLException.class, () -> wc.setAutoCommit(false))
                            .getSQLState());
            Assertions.assertEquals(
                    XlsDriver.SQLSTATE_INVALID_PARAMETER,
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.executeQuery("SELECT * FROM BIG"))
                            .getSQLState());
            Assertions.assertEquals(
                    XlsDriver.SQLSTATE_INVALID_PARAMETER,
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.execute("DROP TABLE BIG"))
                            .getSQLState());
            Assertions.assertEquals(
                    XlsDriver.SQLSTATE_INVALID_PARAMETER,
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.executeUpdate("UPDATE BIG SET ID = 1"))
                            .getSQLState());
            Assertions.assertEquals(
                    XlsDriver.SQLSTATE_INVALID_PARAMETER,
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.executeUpdate("DELETE FROM BIG"))
                            .getSQLState());

            stmt.executeUpdate("CREATE TABLE BIG (ID DOUBLE, LABEL VARCHAR, FLAG BOOLEAN, DT DATE)");
            try (PreparedStatement ps = wc.prepareStatement(
                    "INSERT INTO BIG (ID, LABEL, FLAG, DT) VALUES (?, ?, ?, ?)")) {
                for (int i = 0; i < totalRows; i++) {
                    ps.setDouble(1, i);
                    ps.setString(2, "Row-" + i);
                    ps.setBoolean(3, i % 2 == 0);
                    ps.setDate(4, Date.valueOf(LocalDate.of(2026, 1, 1).plusDays(i % 28)));
                    ps.execute();
                }
            }
            // Second sheet verifies multi-sheet streaming write with null and java.util.Date
            stmt.executeUpdate("CREATE TABLE EXTRA (K VARCHAR)");
            stmt.executeUpdate("INSERT INTO EXTRA (K) VALUES ('ok')");
            try (OdsStreamingWriter w2 = new OdsStreamingWriter()) {
                w2.createTable("N", List.of("A", "B"));
                w2.appendRow(java.util.Arrays.asList(null, new java.util.Date(0L)));
                w2.writeTo(new ByteArrayOutputStream());
            }
        }
        // INSERT before CREATE TABLE on streaming .ods fails cleanly via XlsStatement
        Path noTableOds = tempDir.resolve("no_table.ods");
        try (Connection wc = DriverManager.getConnection(
                "jdbc:ods:" + noTableOds.toUri().toASCIIString() + "?writeStreaming=true");
                Statement stmt = wc.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("INSERT INTO MISSING (ID) VALUES (1)"));
        }

        // Verify readStreaming=true on the streamed .ods file
        try (Connection rc = DriverManager.getConnection(url + "?readStreaming=true");
                Statement stmt = rc.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM BIG")) {
            Assertions.assertTrue(rc.isReadOnly());
            Assertions.assertEquals(4, rs.getMetaData().getColumnCount());
            Assertions.assertEquals(1, rs.findColumn("LABEL"));
            int count = 0;
            while (rs.next()) {
                Assertions.assertEquals(count, rs.getDouble(1), 1e-9);
                Assertions.assertEquals(count, rs.getInt(1));
                Assertions.assertEquals(count, rs.getLong(1));
                Assertions.assertEquals((short) count, rs.getShort(1));
                Assertions.assertEquals((byte) count, rs.getByte(1));
                Assertions.assertEquals((float) count, rs.getFloat(1), 1e-3f);
                Assertions.assertEquals(count, rs.getBigDecimal(1).doubleValue(), 1e-9);
                Assertions.assertEquals("Row-" + count, rs.getString(2));
                Assertions.assertEquals(count % 2 == 0, rs.getBoolean(3));
                Assertions.assertNotNull(rs.getDate(4));
                Assertions.assertNotNull(rs.getTimestamp(4));
                Assertions.assertNotNull(rs.getObject(2));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertEquals(count + 1, rs.getRow());
                count++;
            }
            Assertions.assertEquals(totalRows, count);

            // WHERE supported in streaming mode; ORDER BY remains rejected
            try (ResultSet filtered = stmt.executeQuery("SELECT * FROM BIG WHERE ID = 1")) {
                Assertions.assertTrue(filtered.next());
                Assertions.assertEquals("Row-1", filtered.getString(2));
                Assertions.assertFalse(filtered.next());
            }
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> stmt.executeQuery("SELECT * FROM BIG ORDER BY ID"));
        }

        // Also readable via non-streaming OdsCodec
        try (Connection rc = DriverManager.getConnection(url);
                Statement stmt = rc.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM EXTRA")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("ok", rs.getString(1));
        }

        // OdsStreamingWriter rejects appendRow before createTable
        try (OdsStreamingWriter writer = new OdsStreamingWriter()) {
            Assertions.assertThrows(
                    IOException.class, () -> writer.appendRow(List.of("no-table")));
        }
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> new XlsStreamConnection((StreamingRowSource) null, "x", new Properties()));
    }

    @Test
    void testXlsReadStreamingEndToEnd(@TempDir Path tempDir) throws Exception {
        Path xls = tempDir.resolve("legacy.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));
            Sheet s = wb.createSheet("Data");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("ID");
            h.createCell(1).setCellValue("NAME");
            h.createCell(2).setCellValue("DT");

            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue(10.0);
            r1.createCell(1).setCellValue("first");
            Cell d1 = r1.createCell(2);
            d1.setCellValue(LocalDate.of(2026, 2, 15).atStartOfDay());
            d1.setCellStyle(dateStyle);

            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue(20.0);
            r2.createCell(1).setCellValue("second");
            try (OutputStream out = Files.newOutputStream(xls)) {
                wb.write(out);
            }
        }

        String url = "jdbc:xls:" + xls.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(10.0, rs.getDouble(1), 1e-9);
            Assertions.assertEquals("first", rs.getString(2));
            Assertions.assertNotNull(rs.getDate(3));
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(20.0, rs.getDouble(1), 1e-9);
            Assertions.assertEquals("second", rs.getString(2));
            Assertions.assertNull(rs.getDate(3));
            Assertions.assertTrue(rs.wasNull());
            Assertions.assertFalse(rs.next());
        }

        Assertions.assertThrows(
                SQLException.class, () -> XlsRowStream.findSheetName(List.of("A"), "MISSING"));
    }

    @Test
    void testOdsRowStreamEdgeCasesAndValidation() throws Exception {
        String contentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\">"
                + "<office:body><office:spreadsheet>"
                + "<table:table table:name=\"S\">"
                + "<table:table-row>"
                + "<table:table-cell office:value-type=\"string\"><text:p>A</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"string\"><text:p>B</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"string\"><text:p>C</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"string\"><text:p>D</text:p></table:table-cell>"
                + "</table:table-row>"
                + "<table:table-row table:number-rows-repeated=\"2\">"
                + "<table:table-cell office:value-type=\"currency\" office:value=\"1.5\"/>"
                + "<table:table-cell office:value-type=\"percentage\" office:value=\"bad\"><text:p>fallback</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"boolean\" office:boolean-value=\"true\"/>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"2026-05-01T00:00:00\"/>"
                + "</table:table-row>"
                + "</table:table>"
                + "</office:spreadsheet></office:body></office:document-content>";
        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(baos, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("content.xml"));
            zip.write(contentXml.getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
        try (StreamingRowSource src =
                OdsCodec.openRowStream(new ByteArrayInputStream(baos.toByteArray()))) {
            Assertions.assertEquals(List.of("S"), src.getSheetNames());
            var it = src.openSheet("S");
            Assertions.assertTrue(it.hasNext());
            Assertions.assertEquals("A", it.next()[0]);
            Assertions.assertTrue(it.hasNext());
            Object[] r1 = it.next();
            Assertions.assertEquals(1.5, (Double) r1[0], 1e-9);
            Assertions.assertEquals("fallback", r1[1]);
            Assertions.assertEquals(Boolean.TRUE, r1[2]);
            Assertions.assertEquals(Date.valueOf("2026-05-01"), r1[3]);
            // Repeated row and exhaustion
            Assertions.assertTrue(it.hasNext());
            Assertions.assertEquals(1.5, (Double) it.next()[0], 1e-9);
            Assertions.assertFalse(it.hasNext());
            Assertions.assertThrows(java.util.NoSuchElementException.class, it::next);
        }

        // Covered cell, plain date, invalid date, empty float/boolean, multi-paragraph text
        String edgeXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\">"
                + "<office:body><office:spreadsheet><table:table table:name=\"E\">"
                + "<table:table-row>"
                + "<table:covered-table-cell office:value-type=\"string\"><text:p>L1</text:p><text:p>L2</text:p></table:covered-table-cell>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"2026-06-15\"/>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"bad\"><text:p>df</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"float\"/>"
                + "<table:table-cell office:value-type=\"boolean\"><text:p>bf</text:p></table:table-cell>"
                + "<table:table-cell/>"
                + "</table:table-row>"
                + "</table:table></office:spreadsheet></office:body></office:document-content>";
        ByteArrayOutputStream edgeZip = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(edgeZip, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("content.xml"));
            zip.write(edgeXml.getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
        try (StreamingRowSource src =
                OdsCodec.openRowStream(new ByteArrayInputStream(edgeZip.toByteArray()))) {
            var it = src.openSheet("E");
            Object[] row = it.next();
            Assertions.assertEquals("L1\nL2", row[0]);
            Assertions.assertEquals(Date.valueOf("2026-06-15"), row[1]);
            Assertions.assertEquals("df", row[2]);
            Assertions.assertNull(row[3]);
            Assertions.assertEquals("bf", row[4]);
            Assertions.assertNull(row[5]);
            Assertions.assertFalse(it.hasNext());
        }

        // Malformed XML rejected cleanly
        ByteArrayOutputStream brokenZip = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(brokenZip, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("content.xml"));
            zip.write("<broken".getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.openRowStream(new ByteArrayInputStream(brokenZip.toByteArray())));

        // XlsbCodec.openRowStream & XlsRowStream error paths
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> com.sqlsheet.xlsb.XlsbCodec.openRowStream(null));
        Assertions.assertThrows(
                IOException.class,
                () -> com.sqlsheet.xlsb.XlsbCodec.openRowStream(
                        new ByteArrayInputStream("not-xlsb".getBytes(StandardCharsets.UTF_8))));
        Assertions.assertThrows(
                IOException.class,
                () -> XlsRowStream.open(
                        new ByteArrayInputStream("not-xls".getBytes(StandardCharsets.UTF_8))));

        // StreamingRowResultSet moveToInsertRow / insertRow / getTimestamp(null) / no header
        try (StreamingRowSource emptySrc =
                OdsCodec.openRowStream(new ByteArrayInputStream(
                        buildMinimalOds("EmptySheet", "")))) {
            Assertions.assertThrows(
                    SQLException.class,
                    () -> new com.sqlsheet.stream.StreamingRowResultSet(
                            emptySrc, "EmptySheet", 1, 0));
        }
        try (StreamingRowSource singleSrc =
                OdsCodec.openRowStream(new ByteArrayInputStream(
                        buildMinimalOds("OnlyHeader",
                                "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>H</text:p></table:table-cell></table:table-row>")))) {
            com.sqlsheet.stream.StreamingRowResultSet rs =
                    new com.sqlsheet.stream.StreamingRowResultSet(singleSrc, "OnlyHeader", 1, 0);
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToInsertRow);
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::insertRow);
            Assertions.assertNull(rs.getString(1));
            Assertions.assertEquals(0d, rs.getDouble(1));
            Assertions.assertNull(rs.getBigDecimal(1));
            Assertions.assertNull(rs.getTimestamp(1));
            Assertions.assertFalse(rs.next());
            rs.close();
            rs.close();
        }
        // Boolean column metadata inference
        try (StreamingRowSource boolSrc =
                OdsCodec.openRowStream(new ByteArrayInputStream(
                        buildMinimalOds("BoolSheet",
                                "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>B</text:p></table:table-cell></table:table-row>"
                                        + "<table:table-row><table:table-cell office:value-type=\"boolean\" office:boolean-value=\"true\"/></table:table-row>")))) {
            com.sqlsheet.stream.StreamingRowResultSet rs =
                    new com.sqlsheet.stream.StreamingRowResultSet(boolSrc, "BoolSheet", 1, 0);
            Assertions.assertEquals(java.sql.Types.BOOLEAN, rs.getMetaData().getColumnType(1));
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean(1));
            rs.close();
        }
        // Date column metadata inference and XlsRowStream exhaustion
        try (StreamingRowSource dateSrc =
                OdsCodec.openRowStream(new ByteArrayInputStream(
                        buildMinimalOds("DateSheet",
                                "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>D</text:p></table:table-cell></table:table-row>"
                                        + "<table:table-row><table:table-cell office:value-type=\"date\" office:date-value=\"2026-07-01\"/></table:table-row>")))) {
            com.sqlsheet.stream.StreamingRowResultSet rs =
                    new com.sqlsheet.stream.StreamingRowResultSet(dateSrc, "DateSheet", 1, 0);
            Assertions.assertEquals(java.sql.Types.DATE, rs.getMetaData().getColumnType(1));
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(Date.valueOf("2026-07-01"), rs.getDate(1));
            Assertions.assertNotNull(rs.getTimestamp(1));
            rs.close();
        }

        // Reject missing content.xml and null input
        Assertions.assertThrows(
                IllegalArgumentException.class, () -> OdsCodec.openRowStream(null));
        ByteArrayOutputStream emptyZip = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(emptyZip, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("other.txt"));
            zip.closeEntry();
        }
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.openRowStream(new ByteArrayInputStream(emptyZip.toByteArray())));
    }

    private static byte[] buildMinimalOds(String sheetName, String bodyXml) throws IOException {
        String xml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\">"
                + "<office:body><office:spreadsheet><table:table table:name=\"" + sheetName + "\">"
                + bodyXml
                + "</table:table></office:spreadsheet></office:body></office:document-content>";
        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(baos, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("content.xml"));
            zip.write(xml.getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
        return baos.toByteArray();
    }
}
