package com.sqlsheet;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.SQLException;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.Properties;

class XlsResultSetAndMetaDataTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testTypedGettersAndFormulaCells() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Types");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("NUM");
            h.createCell(1).setCellValue("BOOL");
            h.createCell(2).setCellValue("STR");
            h.createCell(3).setCellValue("DT");
            h.createCell(4).setCellValue("FNUM");
            h.createCell(5).setCellValue("FBOOL");
            h.createCell(6).setCellValue("FSTR");
            h.createCell(7).setCellValue("FERR");
            h.createCell(8).setCellValue("BLANK");

            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue(12.5);
            r1.createCell(1).setCellValue(true);
            r1.createCell(2).setCellValue("abc");
            Cell dc = r1.createCell(3);
            dc.setCellValue(Date.valueOf(LocalDate.of(2026, 2, 14)));
            dc.setCellStyle(dateStyle);
            r1.createCell(4).setCellFormula("A2*2");
            r1.createCell(5).setCellFormula("A2>5");
            r1.createCell(6).setCellFormula("CONCAT(\"x\",\"y\")");
            r1.createCell(7).setCellFormula("1/0");
            wb.getCreationHelper().createFormulaEvaluator().evaluateFormulaCell(r1.getCell(6));

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.next());

            Assertions.assertEquals(12.5, rs.getDouble(1), 1e-9);
            Assertions.assertEquals(12.5, rs.getDouble("NUM"), 1e-9);
            Assertions.assertEquals((byte) 12, rs.getByte(1));
            Assertions.assertEquals((byte) 12, rs.getByte("NUM"));
            Assertions.assertEquals((short) 12, rs.getShort(1));
            Assertions.assertEquals((short) 12, rs.getShort("NUM"));
            Assertions.assertEquals(12, rs.getInt(1));
            Assertions.assertEquals(12, rs.getInt("NUM"));
            Assertions.assertEquals(12L, rs.getLong(1));
            Assertions.assertEquals(12L, rs.getLong("NUM"));
            Assertions.assertEquals(12.5f, rs.getFloat(1), 1e-5);
            Assertions.assertEquals(12.5f, rs.getFloat("NUM"), 1e-5);
            Assertions.assertEquals("12.5", rs.getString(1));
            Assertions.assertTrue(rs.getBoolean(2));
            Assertions.assertTrue(rs.getBoolean("BOOL"));
            Assertions.assertEquals("true", rs.getString(2));
            Assertions.assertEquals("abc", rs.getString("STR"));
            Assertions.assertNotNull(rs.getTimestamp(4));
            Assertions.assertNotNull(rs.getTimestamp("DT"));

            // Formula cells
            Assertions.assertEquals(25.0, rs.getDouble(5), 1e-9);
            Assertions.assertEquals((byte) 25, rs.getByte(5));
            Assertions.assertEquals((short) 25, rs.getShort(5));
            Assertions.assertEquals(25, rs.getInt(5));
            Assertions.assertEquals(25L, rs.getLong(5));
            Assertions.assertEquals(25f, rs.getFloat(5), 1e-5);
            Assertions.assertEquals(25.0, rs.getObject(5));
            Assertions.assertEquals("25.0", rs.getString(5));
            Assertions.assertTrue(rs.getBoolean(6));
            Assertions.assertEquals(Boolean.TRUE, rs.getObject(6));
            Assertions.assertEquals("xy", rs.getObject(7));
            Assertions.assertEquals("xy", rs.getString(7));

            // Error formula throws SQLException
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getByte(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getShort(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getInt(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getLong(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getFloat(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(8));
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(8));

            // Mismatched formula return types
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(6));
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(7));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(5));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(7));

            // Blank cells set wasNull()
            Assertions.assertFalse(rs.getBoolean(9));
            Assertions.assertTrue(rs.wasNull());
            Assertions.assertEquals(0.0, rs.getDouble(9));
            Assertions.assertEquals((byte) 0, rs.getByte(9));
            Assertions.assertEquals((short) 0, rs.getShort(9));
            Assertions.assertEquals(0, rs.getInt(9));
            Assertions.assertEquals(0L, rs.getLong(9));
            Assertions.assertEquals(0f, rs.getFloat(9));
            Assertions.assertNull(rs.getString(9));
            Assertions.assertNull(rs.getObject(9));
            Assertions.assertNull(rs.getTimestamp(9));

            // Updaters
            rs.moveToInsertRow();
            rs.updateBoolean(2, false);
            rs.updateBoolean("BOOL", true);
            rs.updateByte(1, (byte) 1);
            rs.updateByte("NUM", (byte) 2);
            rs.updateShort(1, (short) 3);
            rs.updateShort("NUM", (short) 4);
            rs.updateInt(1, 5);
            rs.updateInt("NUM", 6);
            rs.updateLong(1, 7L);
            rs.updateLong("NUM", 8L);
            rs.updateFloat(1, 1.5f);
            rs.updateFloat("NUM", 2.5f);
            rs.updateDouble(1, 3.5);
            rs.updateDouble("NUM", 4.5);

            rs.close();
        }
    }

    @Test
    void testConnectionAndClasspathMetaData() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S1");
            try (XlsConnection conn = new XlsConnection(wb, new Properties())) {
                Assertions.assertTrue(conn.isReadOnly());
                Assertions.assertFalse(conn.isClosed());
                Assertions.assertTrue(conn.getAutoCommit());
                Assertions.assertNull(conn.getCatalog());
                Assertions.assertEquals(Connection.TRANSACTION_NONE, conn.getTransactionIsolation());
                Assertions.assertNull(conn.getWarnings());
                Assertions.assertNull(conn.getTypeMap());
                Assertions.assertThrows(SQLException.class, conn::commit);
                Assertions.assertThrows(SQLException.class, conn::rollback);
                SQLException acEx = Assertions.assertThrows(
                        SQLException.class, () -> conn.setAutoCommit(false));
                Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, acEx.getSQLState());
                conn.clearWarnings();
                conn.setClientInfo("k", "v");
                conn.setClientInfo(new Properties());

                DatabaseMetaData md = conn.getMetaData();
                Assertions.assertEquals("Microsoft Excel", md.getDatabaseProductName());
                Assertions.assertEquals("2007", md.getDatabaseProductVersion());
                Assertions.assertEquals("SQLSheet", md.getDriverName());
                Assertions.assertTrue(md.allTablesAreSelectable());
                Assertions.assertFalse(md.allProceduresAreCallable());
                Assertions.assertTrue(md.usesLocalFiles());
                Assertions.assertFalse(md.usesLocalFilePerTable());
                Assertions.assertEquals("\"", md.getIdentifierQuoteString());
                Assertions.assertSame(conn, md.getConnection());
                Assertions.assertTrue(md.getTables(null, null, "%", null).next());
                Assertions.assertTrue(md.getSchemas().next());
                Assertions.assertFalse(md.getCatalogs().next());
                Assertions.assertTrue(md.getTableTypes().next());
                Assertions.assertEquals(Connection.TRANSACTION_NONE,
                        md.getDefaultTransactionIsolation());
                Assertions.assertTrue(md.supportsMinimumSQLGrammar());
                Assertions.assertFalse(md.supportsTransactions());
                Assertions.assertEquals(0, md.getMaxColumnsInGroupBy());
            }
        }

        // Verify close() updates isClosed()
        Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
        try (Statement stmt = c.createStatement()) {
            Assertions.assertFalse(stmt.isClosed());
            Assertions.assertFalse(stmt.isPoolable());
            stmt.setPoolable(true);
            stmt.closeOnCompletion();
            Assertions.assertTrue(stmt.isCloseOnCompletion());
        }
        c.close();
        Assertions.assertTrue(c.isClosed());
    }

    @Test
    void testResolveSqlTypeErrorConsistency() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet sh = wb.createSheet("ERRS");
            Row r0 = sh.createRow(0);
            r0.createCell(0).setCellValue("DIRECT_ERR");
            r0.createCell(1).setCellValue("FORMULA_ERR");
            Row r1 = sh.createRow(1);
            r1.createCell(0).setCellErrorValue(org.apache.poi.ss.usermodel.FormulaError.DIV0.getCode());
            Cell f = r1.createCell(1);
            f.setCellFormula("1/0");
            wb.getCreationHelper().createFormulaEvaluator().evaluateFormulaCell(f);

            RuntimeException directEx = Assertions.assertThrows(
                    RuntimeException.class,
                    () -> AbstractXlsResultSetMetaData.resolveSqlType(r1.getCell(0), 1, 0));
            RuntimeException formulaEx = Assertions.assertThrows(
                    RuntimeException.class,
                    () -> AbstractXlsResultSetMetaData.resolveSqlType(r1.getCell(1), 1, 1));
            Assertions.assertTrue(directEx.getMessage().contains("The ExcelType ( ERROR )"));
            Assertions.assertTrue(formulaEx.getMessage().contains("The ExcelType ( ERROR )"));
        }
    }

    @Test
    void testBooleanColumnMetaDataAndMixedWidening() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet sh = wb.createSheet("BOOL_META");
            Row h = sh.createRow(0);
            h.createCell(0).setCellValue("FLAG");
            h.createCell(1).setCellValue("MIXED_STR");
            h.createCell(2).setCellValue("MIXED_NUM");
            h.createCell(3).setCellValue("NUM");
            h.createCell(4).setCellValue("DT");

            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r1 = sh.createRow(1);
            r1.createCell(0).setCellValue(true);
            r1.createCell(1).setCellValue(true);
            r1.createCell(2).setCellValue(true);
            r1.createCell(3).setCellValue(10.0);
            Cell d1 = r1.createCell(4);
            d1.setCellValue(Date.valueOf(LocalDate.of(2026, 5, 1)));
            d1.setCellStyle(dateStyle);

            Row r2 = sh.createRow(2);
            r2.createCell(0).setCellValue(false);
            r2.createCell(1).setCellValue("yes");
            r2.createCell(2).setCellValue(1.0);
            r2.createCell(3).setCellValue(20.0);
            Cell d2 = r2.createCell(4);
            d2.setCellValue(Date.valueOf(LocalDate.of(2026, 5, 2)));
            d2.setCellStyle(dateStyle);

            try (XlsResultSet rs = new XlsResultSet(wb, sh, 1, 0)) {
                java.sql.ResultSetMetaData md = rs.getMetaData();
                Assertions.assertEquals(java.sql.Types.BOOLEAN, md.getColumnType(1));
                Assertions.assertEquals("BOOLEAN", md.getColumnTypeName(1));
                Assertions.assertEquals("java.lang.Boolean", md.getColumnClassName(1));
                Assertions.assertEquals(java.sql.Types.VARCHAR, md.getColumnType(2));
                Assertions.assertEquals(java.sql.Types.VARCHAR, md.getColumnType(3));
                Assertions.assertEquals(java.sql.Types.DOUBLE, md.getColumnType(4));
                Assertions.assertEquals(java.sql.Types.DATE, md.getColumnType(5));
            }
        }
    }
}
