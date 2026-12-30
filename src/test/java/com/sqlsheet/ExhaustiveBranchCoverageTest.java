/*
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

import com.sqlsheet.stream.AbstractXlsSheetIterator;
import com.sqlsheet.stream.XlsSheetIterator;
import com.sqlsheet.stream.XlsStreamConnection;
import com.sqlsheet.stream.XlsStreamPreparedStatement;
import org.apache.poi.hssf.record.BlankRecord;
import org.apache.poi.hssf.record.BoolErrRecord;
import org.apache.poi.hssf.record.FormulaRecord;
import org.apache.poi.hssf.record.LabelRecord;
import org.apache.poi.hssf.record.LabelSSTRecord;
import org.apache.poi.hssf.record.NoteRecord;
import org.apache.poi.hssf.record.StringRecord;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.lang.reflect.Method;
import java.math.BigDecimal;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.util.Calendar;
import java.util.Collections;
import java.util.Properties;

class ExhaustiveBranchCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testResultSetImplAllRemainingLinesAndBranches() throws SQLException {
        ResultSetImpl rs = new ResultSetImpl(
                new Object[] {"S", String.class},
                new Object[] {"B", Boolean.class},
                new Object[] {"BY", Byte.class},
                new Object[] {"SH", Short.class},
                new Object[] {"I", Integer.class},
                new Object[] {"L", Long.class},
                new Object[] {"F", Float.class},
                new Object[] {"D", Double.class},
                new Object[] {"BD", BigDecimal.class},
                new Object[] {"DT", Date.class},
                new Object[] {"TM", Time.class},
                new Object[] {"TS", Timestamp.class});
        rs.addRow("hello", true, (byte) 1, (short) 2, 3, 4L, 5f, 6d,
                BigDecimal.ONE, Date.valueOf(LocalDate.of(2026, 1, 1)),
                Time.valueOf("01:02:03"), Timestamp.valueOf("2026-01-01 01:02:03"));
        Assertions.assertTrue(rs.next());

        // Out-of-bounds index on every typed getter
        Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getByte(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getShort(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getInt(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getLong(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getFloat(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getDate(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getTime(99));
        Assertions.assertThrows(SQLException.class, () -> rs.getTimestamp(99));

        // Missing label on every typed getter
        Assertions.assertThrows(SQLException.class, () -> rs.getBoolean("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getByte("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getShort("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getInt("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getLong("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getFloat("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getDate("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getTime("NO"));
        Assertions.assertThrows(SQLException.class, () -> rs.getTimestamp("NO"));

        // Cursor boundary false branches
        Assertions.assertFalse(rs.isBeforeFirst());
        Assertions.assertFalse(rs.isAfterLast());
        Assertions.assertTrue(rs.isFirst());
        Assertions.assertTrue(rs.isLast());
        rs.beforeFirst();
        Assertions.assertFalse(rs.isFirst());
        Assertions.assertFalse(rs.isLast());
        Assertions.assertFalse(rs.previous());
        Assertions.assertFalse(rs.absolute(-1));
        Assertions.assertFalse(rs.relative(99));

        // Remaining UnsupportedOperationException stubs
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getObject(1, Collections.emptyMap()));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getObject("S", Collections.emptyMap()));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRef(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRef("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBlob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBlob("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getClob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getClob("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getArray(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getArray("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getURL(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getURL("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRef(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRef("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob(1, (java.sql.Blob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob("S", (java.sql.Blob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, (java.sql.Clob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("S", (java.sql.Clob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateArray(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateArray("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRowId(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRowId("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRowId(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRowId("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getHoldability);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNString(1, "x"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNString("S", "x"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, (java.sql.NClob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateNClob("S", (java.sql.NClob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNClob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNClob("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getSQLXML(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getSQLXML("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateSQLXML(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateSQLXML("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNString(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNString("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNCharacterStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNCharacterStream("S"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob("S", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("S", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob(1, (InputStream) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob("S", (InputStream) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("S", (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateNClob("S", (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.unwrap(Object.class));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.isWrapperFor(Object.class));
    }

    @Test
    void testXlsResultSetFormulaAndEdgeBranches() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Formulas");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("FNUM");
            h.createCell(1).setCellValue("FBOOL");
            h.createCell(2).setCellValue("FSTR");
            h.createCell(3).setCellValue("FERR");
            h.createCell(4).setCellValue("FDATE");
            h.createCell(5).setCellValue("EMPTY");
            h.createCell(6).setCellValue("DATE");

            CellStyle ds = wb.createCellStyle();
            ds.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r = s.createRow(1);
            r.createCell(0).setCellFormula("10+5");
            r.createCell(1).setCellFormula("1=1");
            r.createCell(2).setCellFormula("CONCAT(\"a\",\"b\")");
            r.createCell(3).setCellFormula("1/0");
            Cell fd = r.createCell(4);
            fd.setCellFormula("DATE(2026,1,15)");
            fd.setCellStyle(ds);
            // col 5 blank
            Cell dc = r.createCell(6);
            dc.setCellValue(Date.valueOf(LocalDate.of(2026, 5, 1)));
            dc.setCellStyle(ds);

            wb.getCreationHelper().createFormulaEvaluator().evaluateFormulaCell(r.getCell(2));

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.next());

            // getBigDecimal on formulas & blank
            Assertions.assertEquals(15.0, rs.getBigDecimal(1).doubleValue(), 1e-9);
            Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(4));
            Assertions.assertNull(rs.getBigDecimal(6));
            Assertions.assertNull(rs.getBigDecimal(6, 2));

            // getDate on formulas & blank & cal
            Assertions.assertNotNull(rs.getDate(5));
            Assertions.assertThrows(SQLException.class, () -> rs.getDate(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getDate(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getDate(4));
            Assertions.assertNull(rs.getDate(6));
            Assertions.assertNull(rs.getDate(6, Calendar.getInstance()));

            // getString on date cell & date formula
            Assertions.assertEquals("2026-05-01", rs.getString(7));
            Assertions.assertEquals("2026-01-15", rs.getString(5));
            Assertions.assertEquals("ab", rs.getString(3));

            // getByte/Float/Int/Long/Short on STRING & BOOLEAN formulas
            Assertions.assertThrows(SQLException.class, () -> rs.getByte(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getByte(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getFloat(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getFloat(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getInt(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getInt(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getLong(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getLong(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getShort(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getShort(3));

            // updateBoolean/Byte/Double/Float/Int/Long on null cells (no-op)
            rs.updateBoolean(6, true);
            rs.updateByte(6, (byte) 1);
            rs.updateDouble(6, 1.0);
            rs.updateFloat(6, 1.0f);
            rs.updateInt(6, 1);
            rs.updateLong(6, 1L);
            rs.updateNull(6);

            rs.close();
        }
    }

    @Test
    void testStreamResultSetBlankAndEdgeBranches(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("stream_edges.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Edges");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("NUM");
            h.createCell(1).setCellValue("STR");
            h.createCell(2).setCellValue("BOOL");
            h.createCell(3).setCellValue("DT");
            h.createCell(4).setCellValue("EMPTY");

            CellStyle ds = wb.createCellStyle();
            ds.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r = s.createRow(1);
            r.createCell(0).setCellValue(7.0);
            r.createCell(1).setCellValue("hi");
            r.createCell(2).setCellValue(true);
            Cell dc = r.createCell(3);
            dc.setCellValue(Date.valueOf(LocalDate.of(2026, 6, 1)));
            dc.setCellStyle(ds);
            // col 4 empty

            wb.createSheet("NoDrop");

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Edges")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertNull(rs.getBigDecimal(5));
            Assertions.assertNull(rs.getBigDecimal(5, 2));
            Assertions.assertNull(rs.getDate(5));
            Assertions.assertNull(rs.getDate(5, Calendar.getInstance()));
            Assertions.assertFalse(rs.getBoolean(5));
            Assertions.assertEquals(0.0, rs.getDouble(5));
            Assertions.assertEquals((byte) 0, rs.getByte(5));
            Assertions.assertEquals(0f, rs.getFloat(5));
            Assertions.assertEquals(0, rs.getInt(5));
            Assertions.assertEquals(0L, rs.getLong(5));
            Assertions.assertEquals((short) 0, rs.getShort(5));
            Assertions.assertNull(rs.getString(5));
            Assertions.assertNull(rs.getObject(5));
            Assertions.assertNull(rs.getTimestamp(5));
            Assertions.assertTrue(rs.getBoolean(3));
            Assertions.assertEquals(Boolean.TRUE, rs.getObject(3));
            Assertions.assertEquals("true", rs.getString(3));
            Assertions.assertEquals("2026-06-01", rs.getString(4));
            Assertions.assertEquals("7", rs.getString(1));
        }

        // XlsStreamPreparedStatement with non-SELECT statement
        try (XlsStreamConnection sc = new XlsStreamConnection(xlsx.toUri().toURL(), new Properties());
                XlsStreamPreparedStatement ps = new XlsStreamPreparedStatement(sc, "DROP TABLE Edges", 1, 0)) {
            Assertions.assertNull(ps.getMetaData());
            Assertions.assertThrows(IllegalStateException.class, ps::executeQuery);
        }
    }

    @Test
    void testStatementDriverAndIteratorsEdgeBranches(@TempDir Path tempDir) throws Exception {
        // XlsStatement edge cases
        try (Workbook wb = new XSSFWorkbook()) {
            Assertions.assertThrows(IllegalArgumentException.class, () -> XlsStatement.getSheetNamed(wb, null));
            Assertions.assertThrows(IllegalArgumentException.class, () -> XlsStatement.getSheetNamed(wb, "  "));
            Assertions.assertThrows(SQLException.class, () -> XlsStatement.getSheetNamed(wb, "Missing"));
            wb.createSheet("A");
            wb.createSheet("B");
            Assertions.assertThrows(SQLException.class, () -> XlsStatement.getSheetNamed(wb, "Missing"));
        }

        // XlsStatement executeUpdate with closeOnCompletion & DROP TABLE
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:ram:///exhaustive_" + System.nanoTime() + ".xlsx");
                Statement s = c.createStatement()) {
            s.closeOnCompletion();
            Assertions.assertEquals(1, s.executeUpdate("CREATE TABLE TEMP_X (C1 INT)"));
        }
        try (Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
                Statement s = c.createStatement()) {
            s.closeOnCompletion();
            Assertions.assertTrue(s.execute("SELECT * FROM \"2009\""));
        }
        try (Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
                PreparedStatement ps = c.prepareStatement("SELECT * FROM \"2009\"")) {
            Assertions.assertNotNull(ps.executeQuery());
        }

        // XlsDriver edge cases
        XlsDriver driver = new XlsDriver();
        Assertions.assertFalse(driver.has(null, "k"));
        Assertions.assertThrows(IOException.class, () -> XlsDriver.toSafeFile(null));
        try (Connection emptyQ = driver.connect("jdbc:xls:classpath:/test.xlsx?", null)) {
            Assertions.assertNotNull(emptyQ);
        }

        // XlsSheetIterator direct record handling
        Path xls = tempDir.resolve("direct.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            wb.createSheet("S1").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xls.toFile())) {
                wb.write(fos);
            }
        }
        XlsSheetIterator it = new XlsSheetIterator(xls.toUri().toURL(), "S1");
        it.processRecord(new BlankRecord());
        BoolErrRecord ber = new BoolErrRecord();
        ber.setValue(true);
        it.processRecord(ber);
        it.processRecord(new LabelRecord());
        it.processRecord(new LabelSSTRecord());
        it.processRecord(new NoteRecord());
        FormulaRecord fr = new FormulaRecord();
        fr.setValue(Double.NaN);
        it.processRecord(fr);
        StringRecord sr = new StringRecord();
        sr.setString("fval");
        it.processRecord(sr);

        // AbstractXlsSheetIterator helpers via reflection/direct access
        Method mCur = AbstractXlsSheetIterator.class.getDeclaredMethod("getCurrentRowValue", int.class);
        mCur.setAccessible(true);
        Assertions.assertNotNull(mCur.invoke(it, 99));
        Method mNext = AbstractXlsSheetIterator.class.getDeclaredMethod("getNextRowValue", int.class);
        mNext.setAccessible(true);
        Assertions.assertNotNull(mNext.invoke(it, 99));
        Method mGetFile = AbstractXlsSheetIterator.class.getDeclaredMethod("getFileName");
        mGetFile.setAccessible(true);
        Assertions.assertNotNull(mGetFile.invoke(it));
        it.remove();

        // XlsxSheetIterator event handler coverage lives in com.sqlsheet.stream.XlsStreamCoverageTest
    }
}
