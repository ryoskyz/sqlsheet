/*
 * Copyright 2026 sqlsheet contributors
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet;

import java.io.FileOutputStream;
import java.io.StringReader;
import java.math.BigDecimal;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Calendar;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Targeted assertions killing surviving PITest mutations in core JDBC classes.
 */
class MutationKillingTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private Path createSampleWorkbook(Path tempDir, String fileName) throws Exception {
        Path xlsx = tempDir.resolve(fileName);
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet sheet = wb.createSheet("T1");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("B_COL");
            header.createCell(1).setCellValue("N_COL");
            header.createCell(2).setCellValue("S_COL");
            header.createCell(3).setCellValue("D_COL");

            Row row1 = sheet.createRow(1);
            row1.createCell(0).setCellValue(false);
            row1.createCell(1).setCellValue(10d);
            row1.createCell(2).setCellValue("init");
            row1.createCell(3).setCellValue(Date.valueOf("2025-05-10"));

            Row row2 = sheet.createRow(2);
            row2.createCell(0).setCellValue(true);
            row2.createCell(1).setCellValue(20d);
            row2.createCell(2).setCellValue("second");
            row2.createCell(3).setCellValue(Date.valueOf("2025-05-11"));

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        return xlsx;
    }

    @Test
    void testResultSetUpdatesReadBackAndCursorBounds(@TempDir Path tempDir) throws Exception {
        Path xlsx = createSampleWorkbook(tempDir, "updates.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet sheet = wb.createSheet("U");
            Row h = sheet.createRow(0);
            h.createCell(0).setCellValue("B");
            h.createCell(1).setCellValue("N");
            h.createCell(2).setCellValue("S");
            Row r = sheet.createRow(1);
            r.createCell(0).setCellValue(false);
            r.createCell(1).setCellValue(1d);
            r.createCell(2).setCellValue("a");

            XlsResultSet rs = new XlsResultSet(wb, sheet, 1, 0);
            Assertions.assertTrue(rs.isBeforeFirst());
            Assertions.assertTrue(rs.next());
            Assertions.assertFalse(rs.isBeforeFirst());
            Assertions.assertTrue(rs.isLast());
            Assertions.assertFalse(rs.getBoolean(1));
            Assertions.assertFalse(rs.wasNull());

            // update by index and label, verifying every write took effect
            rs.updateBoolean(1, true);
            Assertions.assertTrue(r.getCell(0).getBooleanCellValue());
            rs.updateBoolean("B", false);
            Assertions.assertFalse(r.getCell(0).getBooleanCellValue());

            rs.updateByte(2, (byte) 5);
            Assertions.assertEquals(5d, r.getCell(1).getNumericCellValue());
            rs.updateByte("N", (byte) 6);
            Assertions.assertEquals(6d, r.getCell(1).getNumericCellValue());

            rs.updateShort(2, (short) 7);
            Assertions.assertEquals(7d, r.getCell(1).getNumericCellValue());
            rs.updateShort("N", (short) 8);
            Assertions.assertEquals(8d, r.getCell(1).getNumericCellValue());

            rs.updateInt(2, 9);
            Assertions.assertEquals(9d, r.getCell(1).getNumericCellValue());
            rs.updateInt("N", 10);
            Assertions.assertEquals(10d, r.getCell(1).getNumericCellValue());

            rs.updateLong(2, 11L);
            Assertions.assertEquals(11d, r.getCell(1).getNumericCellValue());
            rs.updateLong("N", 12L);
            Assertions.assertEquals(12d, r.getCell(1).getNumericCellValue());

            rs.updateFloat(2, 13.5f);
            Assertions.assertEquals(13.5d, r.getCell(1).getNumericCellValue(), 1e-6);
            rs.updateFloat("N", 14.5f);
            Assertions.assertEquals(14.5d, r.getCell(1).getNumericCellValue(), 1e-6);

            rs.updateDouble(2, 15.25d);
            Assertions.assertEquals(15.25d, r.getCell(1).getNumericCellValue(), 1e-9);
            rs.updateDouble("N", 16.25d);
            Assertions.assertEquals(16.25d, r.getCell(1).getNumericCellValue(), 1e-9);

            rs.updateString(3, "idx");
            Assertions.assertEquals("idx", r.getCell(2).getStringCellValue());
            rs.updateString("S", "lbl");
            Assertions.assertEquals("lbl", r.getCell(2).getStringCellValue());

            rs.updateObject(3, new char[] {'x', 'y'});
            Assertions.assertEquals("xy", r.getCell(2).getStringCellValue());
            rs.updateObject(2, Double.NaN);
            Assertions.assertEquals(0d, r.getCell(1).getNumericCellValue());
            rs.updateObject(2, Double.POSITIVE_INFINITY);
            Assertions.assertEquals(0d, r.getCell(1).getNumericCellValue());
            rs.updateObject(2, Double.NEGATIVE_INFINITY);
            Assertions.assertEquals(0d, r.getCell(1).getNumericCellValue());
            rs.updateObject(1, Boolean.TRUE);
            Assertions.assertTrue(r.getCell(0).getBooleanCellValue());
            rs.updateObject(3, null);
            Assertions.assertEquals("", r.getCell(2).getStringCellValue());

            rs.updateNull(3);
            Assertions.assertEquals("", r.getCell(2).getStringCellValue());
            rs.updateString(3, "again");
            rs.updateNull("S");
            Assertions.assertEquals("", r.getCell(2).getStringCellValue());

            // last() and previous() return values
            Assertions.assertTrue(rs.last());
            Assertions.assertTrue(rs.isLast());
            Assertions.assertTrue(rs.previous());
            Assertions.assertTrue(rs.isBeforeFirst());
            Assertions.assertFalse(rs.previous());
            rs.close();
        }

        // Verify getDate(col, Calendar) applies all 4 time components
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString());
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM T1")) {
            Assertions.assertTrue(rs.next());
            Calendar target = Calendar.getInstance();
            target.set(Calendar.HOUR_OF_DAY, 13);
            target.set(Calendar.MINUTE, 45);
            target.set(Calendar.SECOND, 22);
            target.set(Calendar.MILLISECOND, 789);
            Date adjusted = rs.getDate(4, target);
            Calendar check = Calendar.getInstance();
            check.setTime(adjusted);
            Assertions.assertEquals(13, check.get(Calendar.HOUR_OF_DAY));
            Assertions.assertEquals(45, check.get(Calendar.MINUTE));
            Assertions.assertEquals(22, check.get(Calendar.SECOND));
            Assertions.assertEquals(789, check.get(Calendar.MILLISECOND));

            // Re-executing SELECT resets cursor to beforeFirst
            try (ResultSet reset = stmt.executeQuery("SELECT * FROM T1")) {
                Assertions.assertTrue(reset.isBeforeFirst());
                Assertions.assertTrue(reset.next());
                Assertions.assertEquals(10d, reset.getDouble(2));
            }
        }
    }

    @Test
    void testStatementWritePersistenceAndCloseOnCompletion(@TempDir Path tempDir) throws Exception {
        Path xlsx = createSampleWorkbook(tempDir, "persist.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();

        // CREATE TABLE + INSERT INTO persist on disk
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE T2 (C1 INT, C2 VARCHAR(20))");
            stmt.executeUpdate("INSERT INTO T2 (C1, C2) VALUES (1, 'hello')");
        }
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            try (ResultSet rs = stmt.executeQuery("SELECT * FROM T2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("hello", rs.getString(2));
            }
            // DROP TABLE persists removal on disk
            stmt.execute("DROP TABLE T2");
        }
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            Assertions.assertThrows(SQLException.class, () -> stmt.executeQuery("SELECT * FROM T2"));
        }

        // closeOnCompletion on Statement.execute / executeUpdate
        try (Connection conn = DriverManager.getConnection(url)) {
            Statement s1 = conn.createStatement();
            Assertions.assertTrue(s1.execute("SELECT * FROM T1"));
            Assertions.assertFalse(s1.isClosed());
            s1.closeOnCompletion();
            Assertions.assertTrue(s1.execute("SELECT * FROM T1"));
            Assertions.assertTrue(s1.isClosed());

            Statement s2 = conn.createStatement();
            s2.closeOnCompletion();
            Assertions.assertEquals(1, s2.executeUpdate("SELECT * FROM T1"));
            Assertions.assertTrue(s2.isClosed());

            // PreparedStatement closeOnCompletion with executeUpdate
            PreparedStatement ps = conn.prepareStatement("SELECT * FROM T1");
            Assertions.assertFalse(ps.isCloseOnCompletion());
            ps.closeOnCompletion();
            Assertions.assertEquals(-1, ps.executeUpdate());
            Assertions.assertTrue(ps.isClosed());
        }

        // Streaming Statement / PreparedStatement closeOnCompletion closes the ResultSet
        String streamUrl = url + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(streamUrl)) {
            Statement s1 = conn.createStatement();
            Assertions.assertFalse(s1.execute("SELECT * FROM T1"));
            Assertions.assertFalse(s1.isClosed());
            s1.closeOnCompletion();
            Assertions.assertFalse(s1.execute("SELECT * FROM T1"));
            Assertions.assertFalse(s1.isClosed());

            Statement s2 = conn.createStatement();
            s2.closeOnCompletion();
            Assertions.assertEquals(-1, s2.executeUpdate("SELECT * FROM T1"));
            Assertions.assertFalse(s2.isClosed());

            PreparedStatement ps1 = conn.prepareStatement("SELECT * FROM T1");
            Assertions.assertFalse(ps1.isCloseOnCompletion());
            Assertions.assertTrue(ps1.execute());
            Assertions.assertFalse(ps1.isClosed());
            ps1.closeOnCompletion();
            Assertions.assertTrue(ps1.execute());
            Assertions.assertFalse(ps1.isClosed());

            PreparedStatement ps2 = conn.prepareStatement("SELECT * FROM T1");
            ps2.closeOnCompletion();
            Assertions.assertEquals(-1, ps2.executeUpdate());
            Assertions.assertFalse(ps2.isClosed());
        }
    }

    @Test
    void testPreparedStatementParameterSettersAndClear(@TempDir Path tempDir) throws Exception {
        Path xlsx = createSampleWorkbook(tempDir, "params.xlsx");
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString());
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate(
                    "CREATE TABLE P (C1 VARCHAR(20), C2 VARCHAR(20), C3 VARCHAR(20))");
            try (PreparedStatement ps = conn.prepareStatement(
                    "INSERT INTO P (C1, C2, C3) VALUES (?, ?, ?)")) {
                ps.setBigDecimal(1, BigDecimal.TEN);
                ps.setBoolean(2, true);
                ps.setByte(3, (byte) 4);
                ps.execute();

                ps.clearParameters();
                Assertions.assertThrows(SQLException.class, ps::execute);

                ps.setCharacterStream(1, new StringReader(""), 0);
                ps.setString(2, "ok");
                ps.setInt(3, 7);
                ps.execute();
            }
            try (ResultSet rs = stmt.executeQuery("SELECT * FROM P")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(10d, rs.getDouble(1));
                Assertions.assertTrue(rs.getBoolean(2));
                Assertions.assertEquals(4d, rs.getDouble(3));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("", rs.getString(1));
                Assertions.assertEquals("ok", rs.getString(2));
                Assertions.assertEquals(7d, rs.getDouble(3));
            }
        }
    }

    @Test
    void testStreamingResultSetFlagsAndOffsetAndResultSetImplMessages(@TempDir Path tempDir)
            throws Exception {
        Path xlsx = tempDir.resolve("offset.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("O");
            Row h = s.createRow(0);
            h.createCell(1).setCellValue("COL");
            s.createRow(1).createCell(1).setCellValue("first");
            s.createRow(2).createCell(1).setCellValue("second");
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString()
                + "?readStreaming=true&firstColumn=1";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM O")) {
            // XlsStreamingResultSetMetaData advances rowNum to 1 while profiling the first row
            Assertions.assertFalse(rs.isBeforeFirst());
            Assertions.assertTrue(rs.isFirst());
            Assertions.assertTrue(rs.isAfterLast());
            Assertions.assertTrue(rs.isLast());
            Assertions.assertTrue(rs.next());
            Assertions.assertFalse(rs.isBeforeFirst());
            Assertions.assertFalse(rs.isFirst());
            Assertions.assertEquals("first", rs.getString(1));
            Assertions.assertTrue(rs.next());
            Assertions.assertFalse(rs.isFirst());
            Assertions.assertFalse(rs.isAfterLast());
            Assertions.assertFalse(rs.isLast());
            Assertions.assertFalse(rs.last());
            Assertions.assertEquals("second", rs.getString(1));
        }

        // ResultSetImpl closed messages & false boolean return
        ResultSetImpl impl = new ResultSetImpl(
                new Object[] {"NAME", String.class},
                new Object[] {"FLAG", Boolean.class});
        impl.addRow("a", Boolean.FALSE);
        Assertions.assertTrue(impl.next());
        Assertions.assertFalse(impl.getBoolean(2));
        Assertions.assertFalse(impl.getBoolean("FLAG"));
        Assertions.assertFalse(impl.previous());

        impl.close();
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> impl.findColumn("NAME"))
                        .getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> impl.getString(1))
                        .getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> impl.getObject(1))
                        .getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> impl.getObject("NAME"))
                        .getMessage());
    }
}
