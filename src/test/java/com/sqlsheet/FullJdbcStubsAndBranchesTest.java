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

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

import java.math.BigDecimal;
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
import java.util.Properties;

class FullJdbcStubsAndBranchesTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static void exerciseConnectionNyi(Connection c) throws SQLException {
        if (c instanceof XlsConnection) {
            Assertions.assertTrue(c.getAutoCommit());
            c.setAutoCommit(true); // no-op when already true
            SQLException acEx = Assertions.assertThrows(
                    SQLException.class, () -> c.setAutoCommit(false));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, acEx.getSQLState());
        } else {
            Assertions.assertFalse(c.getAutoCommit());
            Assertions.assertThrows(SQLException.class, () -> c.setAutoCommit(true));
        }
        Assertions.assertThrows(SQLException.class, () -> c.setReadOnly(false));
        Assertions.assertThrows(SQLException.class, () -> c.setCatalog("c"));
        Assertions.assertThrows(SQLException.class, () -> c.setTransactionIsolation(0));
        Assertions.assertThrows(SQLException.class, () -> c.setTypeMap(null));
        Assertions.assertThrows(SQLException.class, () -> c.prepareCall("s"));
        Assertions.assertThrows(SQLException.class, () -> c.nativeSQL("s"));
        Assertions.assertThrows(SQLException.class, () -> c.createStatement(0, 0));
        Assertions.assertThrows(SQLException.class, () -> c.prepareCall("s", 0, 0));
        Assertions.assertThrows(SQLException.class, c::getHoldability);
        Assertions.assertThrows(SQLException.class, () -> c.setHoldability(0));
        Assertions.assertThrows(SQLException.class, () -> c.prepareCall("s", 0, 0, 0));
        Assertions.assertThrows(SQLException.class, () -> c.prepareStatement("s", 0));
        Assertions.assertThrows(SQLException.class, () -> c.prepareStatement("s", new int[0]));
        Assertions.assertThrows(SQLException.class, () -> c.prepareStatement("s", new String[0]));
        Assertions.assertThrows(SQLException.class, c::createClob);
        Assertions.assertThrows(SQLException.class, c::createBlob);
        Assertions.assertThrows(SQLException.class, c::createNClob);
        Assertions.assertThrows(SQLException.class, c::createSQLXML);
        Assertions.assertTrue(c.isValid(1));
        Assertions.assertThrows(SQLException.class, () -> c.isValid(-1));
        Assertions.assertNull(c.getClientInfo("k"));
        Assertions.assertTrue(c.getClientInfo().isEmpty());
        Assertions.assertThrows(SQLException.class, () -> c.createArrayOf("T", new Object[0]));
        Assertions.assertThrows(SQLException.class, () -> c.createStruct("T", new Object[0]));
        Assertions.assertThrows(SQLException.class, () -> c.prepareStatement("s", 0, 0, 0));
        Assertions.assertThrows(SQLException.class, () -> c.releaseSavepoint(null));
        Assertions.assertThrows(SQLException.class, () -> c.rollback(null));
        Assertions.assertThrows(SQLException.class, c::setSavepoint);
        Assertions.assertThrows(SQLException.class, () -> c.setSavepoint("sp"));
        Assertions.assertThrows(SQLException.class, () -> c.createStatement(0, 0, 0));
        Assertions.assertThrows(SQLException.class, () -> c.unwrap(Object.class));
        Assertions.assertThrows(SQLException.class, () -> c.isWrapperFor(Object.class));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, c::getSchema);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> c.setSchema("s"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> c.abort(null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> c.setNetworkTimeout(null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, c::getNetworkTimeout);
        c.setClientInfo("k", "v");
        c.setClientInfo(new Properties());
        if (c instanceof XlsConnection) {
            Assertions.assertThrows(SQLException.class, c::commit);
            Assertions.assertThrows(SQLException.class, c::rollback);
        } else {
            c.commit();
            c.rollback();
        }
        c.clearWarnings();
    }

    private static void exerciseStatementNyi(Statement s) throws SQLException {
        Assertions.assertThrows(SQLException.class, () -> s.setEscapeProcessing(true));
        Assertions.assertThrows(SQLException.class, () -> s.setCursorName("c"));
        Assertions.assertThrows(SQLException.class, s::getMaxFieldSize);
        Assertions.assertThrows(SQLException.class, () -> s.setMaxFieldSize(1));
        Assertions.assertThrows(SQLException.class, s::getMaxRows);
        Assertions.assertThrows(SQLException.class, () -> s.setMaxRows(1));
        Assertions.assertThrows(SQLException.class, s::getQueryTimeout);
        Assertions.assertThrows(SQLException.class, () -> s.setQueryTimeout(1));
        Assertions.assertThrows(SQLException.class, s::getWarnings);
        Assertions.assertThrows(SQLException.class, s::getUpdateCount);
        Assertions.assertThrows(SQLException.class, s::getMoreResults);
        Assertions.assertThrows(SQLException.class, () -> s.getMoreResults(0));
        Assertions.assertThrows(SQLException.class, s::getFetchDirection);
        Assertions.assertThrows(SQLException.class, () -> s.setFetchDirection(0));
        Assertions.assertThrows(SQLException.class, s::getFetchSize);
        Assertions.assertThrows(SQLException.class, () -> s.setFetchSize(0));
        Assertions.assertThrows(SQLException.class, s::cancel);
        Assertions.assertThrows(SQLException.class, s::clearWarnings);
        Assertions.assertThrows(SQLException.class, s::getGeneratedKeys);
        Assertions.assertThrows(SQLException.class, () -> s.executeUpdate("s", 0));
        Assertions.assertThrows(SQLException.class, () -> s.executeUpdate("s", new int[0]));
        Assertions.assertThrows(SQLException.class, () -> s.executeUpdate("s", new String[0]));
        Assertions.assertThrows(SQLException.class, () -> s.execute("s", 0));
        Assertions.assertThrows(SQLException.class, () -> s.execute("s", new int[0]));
        Assertions.assertThrows(SQLException.class, () -> s.execute("s", new String[0]));
        Assertions.assertFalse(s.isPoolable());
        s.setPoolable(true);
        Assertions.assertFalse(s.isWrapperFor(Object.class));
        Assertions.assertNull(s.unwrap(Object.class));
    }

    private static void exercisePreparedStatementSetters(PreparedStatement ps) throws SQLException {
        ps.setBigDecimal(1, BigDecimal.ONE);
        ps.setBoolean(1, true);
        ps.setByte(1, (byte) 1);
        ps.setDate(1, Date.valueOf(LocalDate.of(2026, 1, 1)));
        ps.setDouble(1, 1.0);
        ps.setFloat(1, 1.0f);
        ps.setInt(1, 1);
        ps.setLong(1, 1L);
        ps.setShort(1, (short) 1);
        ps.setString(1, "s");
        ps.setTime(1, Time.valueOf("00:00:00"));
        ps.setTimestamp(1, Timestamp.valueOf("2026-01-01 00:00:00"));
        ps.setObject(1, "o");
        ps.clearParameters();

        Assertions.assertThrows(SQLException.class, () -> ps.setTimestamp(1, null, Calendar.getInstance()));
        Assertions.assertThrows(SQLException.class, () -> ps.setTime(1, null, Calendar.getInstance()));
        Assertions.assertThrows(SQLException.class, () -> ps.setArray(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setAsciiStream(1, null, 0));
        Assertions.assertThrows(SQLException.class, () -> ps.setDate(1, null, Calendar.getInstance()));
        Assertions.assertThrows(SQLException.class, () -> ps.setBytes(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setClob(1, (java.sql.Clob) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setObject(1, null, 0));
        Assertions.assertThrows(SQLException.class, () -> ps.setObject(1, null, 0, 0));
        Assertions.assertThrows(SQLException.class, () -> ps.setAsciiStream(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setBinaryStream(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setAsciiStream(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setBinaryStream(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setCharacterStream(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setNCharacterStream(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setBlob(1, (java.io.InputStream) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setNClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setRef(1, null));
        Assertions.assertThrows(SQLException.class, ps::getParameterMetaData);
        Assertions.assertThrows(SQLException.class, () -> ps.setRowId(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setNString(1, "s"));
        Assertions.assertThrows(SQLException.class, () -> ps.setNCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setNClob(1, (java.sql.NClob) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setClob(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setBlob(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setNClob(1, null, 0L));
        Assertions.assertThrows(SQLException.class, () -> ps.setSQLXML(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setBinaryStream(1, null, 0));
        Assertions.assertThrows(SQLException.class, () -> ps.setBlob(1, (java.sql.Blob) null));
        Assertions.assertThrows(SQLException.class, () -> ps.setURL(1, null));
        Assertions.assertThrows(SQLException.class, () -> ps.setUnicodeStream(1, null, 0));
    }

    private static void exerciseResultSetNyi(ResultSet rs) {
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::cancelRowUpdates);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::clearWarnings);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::deleteRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getArray(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getArray("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getAsciiStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getAsciiStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBinaryStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBinaryStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBlob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBlob("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBytes(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBytes("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getCharacterStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getCharacterStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getClob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getClob("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getConcurrency);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getCursorName);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.getObject(1, (java.util.Map<String, Class<?>>) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.getObject("A", (java.util.Map<String, Class<?>>) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRef(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRef("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getURL(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getURL("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getUnicodeStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getUnicodeStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getWarnings);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToCurrentRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::refreshRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.relative(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowDeleted);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowInserted);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowUpdated);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateArray(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateArray("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRowId(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getRowId("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRowId(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRowId("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getHoldability);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNString(1, "s"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNString("A", "s"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, (java.sql.NClob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateNClob("A", (java.sql.NClob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNClob(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNClob("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getSQLXML(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getSQLXML("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateSQLXML(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateSQLXML("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNString(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNString("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNCharacterStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getNCharacterStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob("A", null, 0L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNCharacterStream("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateBlob(1, (java.io.InputStream) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateBlob("A", (java.io.InputStream) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("A", (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNClob(1, (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                () -> rs.updateNClob("A", (java.io.Reader) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBigDecimal(1, BigDecimal.ONE));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBigDecimal("A", BigDecimal.ONE));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob(1, (java.sql.Blob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBlob("A", (java.sql.Blob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBytes(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBytes("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob(1, (java.sql.Clob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateClob("A", (java.sql.Clob) null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDate(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDate("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRef(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateRef("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::updateRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTime(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTime("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTimestamp(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTimestamp("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.unwrap(Object.class));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.isWrapperFor(Object.class));
    }

    @Test
    void testXlsConnectionStatementPreparedStatementAndResultSetFull() throws Exception {
        Assertions.assertThrows(IllegalArgumentException.class,
                () -> new XlsConnection(null, new Properties()));
        Assertions.assertThrows(IllegalArgumentException.class, () -> new XlsStatement(null));

        try (Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx")) {
            exerciseConnectionNyi(c);

            try (Statement s = c.createStatement()) {
                Assertions.assertSame(c, s.getConnection());
                Assertions.assertEquals(ResultSet.CONCUR_READ_ONLY, s.getResultSetConcurrency());
                Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, s.getResultSetType());
                Assertions.assertEquals(ResultSet.CLOSE_CURSORS_AT_COMMIT, s.getResultSetHoldability());
                Assertions.assertThrows(SQLException.class, s::getResultSet);
                Assertions.assertThrows(IllegalArgumentException.class, () -> s.executeQuery(null));
                exerciseStatementNyi(s);
                s.closeOnCompletion();
                Assertions.assertTrue(s.execute("SELECT * FROM \"2009\""));
            }

            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT * FROM \"2009\"", ResultSet.TYPE_FORWARD_ONLY, ResultSet.CONCUR_READ_ONLY)) {
                exercisePreparedStatementSetters(ps);
                Assertions.assertNotNull(ps.getMetaData());
                Assertions.assertEquals(3, ps.getMetaData().getColumnCount());
                Assertions.assertEquals(-1, ps.executeUpdate());
                ps.closeOnCompletion();
                Assertions.assertTrue(ps.isCloseOnCompletion());
                Assertions.assertTrue(ps.execute());
                Assertions.assertNotNull(ps.getResultSet());
                Assertions.assertTrue(ps.isClosed());
                Assertions.assertThrows(SQLException.class, ps::executeUpdate);
            }

            try (Connection w = DriverManager.getConnection(
                    "jdbc:xls:ram:///full_jdbc_" + System.nanoTime() + ".xlsx")) {
                try (PreparedStatement ps = w.prepareStatement(
                        "CREATE TABLE NEW_T (A INT, B VARCHAR(50))")) {
                    Assertions.assertNotNull(ps.executeQuery());
                }
                try (PreparedStatement ps = w.prepareStatement("DROP TABLE NEW_T")) {
                    Assertions.assertThrows(IllegalStateException.class, ps::executeQuery);
                }
            }
        }

        // Direct File-backed XlsConnection persistence (xlsx and ods) + XlsStreamConnection(URL) metadata
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("Save");
            java.io.File outXlsx = java.io.File.createTempFile("sqlsheet_save_", ".xlsx");
            outXlsx.deleteOnExit();
            XlsConnection fc = new XlsConnection(wb, outXlsx, null);
            fc.setWriteRequired(true);
            fc.close();
            Assertions.assertTrue(outXlsx.length() > 0);
        }
        try (Workbook wb = com.sqlsheet.ods.OdsCodec.createEmptyWorkbook()) {
            wb.createSheet("SaveOds");
            java.io.File outOds = java.io.File.createTempFile("sqlsheet_save_", ".ods");
            outOds.deleteOnExit();
            XlsConnection fc = new XlsConnection(wb, outOds, null, null, true, false);
            fc.setWriteRequired(true);
            fc.close();
            Assertions.assertTrue(outOds.length() > 0);
        }
        java.net.URL testXlsxUrl = getClass().getResource("/test.xlsx");
        Assertions.assertNotNull(testXlsxUrl);
        try (com.sqlsheet.stream.XlsStreamConnection sc =
                new com.sqlsheet.stream.XlsStreamConnection(testXlsxUrl, null);
                ResultSet schemas = sc.getMetaData().getSchemas()) {
            Assertions.assertTrue(schemas.next());
            Assertions.assertEquals("test", schemas.getString(1));
        }
        java.io.ByteArrayOutputStream rawXlsx = new java.io.ByteArrayOutputStream();
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S");
            wb.write(rawXlsx);
        }
        try (com.sqlsheet.stream.XlsStreamConnection sc =
                new com.sqlsheet.stream.XlsStreamConnection(
                        new java.io.ByteArrayInputStream(rawXlsx.toByteArray()), null);
                ResultSet schemas = sc.getMetaData().getSchemas()) {
            Assertions.assertTrue(schemas.next());
            Assertions.assertEquals("", schemas.getString(1));
        }

        // XlsResultSet full coverage
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Full");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("N");
            h.createCell(1).setCellValue("S");
            h.createCell(2).setCellValue("D");
            Row r = s.createRow(1);
            r.createCell(0).setCellValue(10.5);
            r.createCell(1).setCellValue("txt");
            r.createCell(2).setCellValue(Date.valueOf(LocalDate.of(2026, 1, 2)));

            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new XlsResultSet(wb, null, 1, 0));
            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new XlsResultSet(null, s, 1, 0));

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.isBeforeFirst());
            Assertions.assertFalse(rs.previous());
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.isFirst());
            Assertions.assertTrue(rs.isLast());
            Assertions.assertFalse(rs.isAfterLast());
            Assertions.assertEquals(1, rs.getRow());
            Assertions.assertEquals(0, rs.findColumn("N"));
            Assertions.assertEquals(ResultSet.FETCH_UNKNOWN, rs.getFetchDirection());
            Assertions.assertEquals(0, rs.getFetchSize());
            rs.setFetchSize(10);
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.setFetchDirection(1));
            Assertions.assertEquals(ResultSet.TYPE_SCROLL_INSENSITIVE, rs.getType());
            Assertions.assertNull(rs.getStatement());

            Assertions.assertEquals(BigDecimal.valueOf(10.5), rs.getBigDecimal(1));
            Assertions.assertEquals(BigDecimal.valueOf(10.5), rs.getBigDecimal("N"));
            Assertions.assertEquals(new BigDecimal("10.50"), rs.getBigDecimal(1, 2));
            Assertions.assertEquals(new BigDecimal("10.50"), rs.getBigDecimal("N", 2));
            Assertions.assertNotNull(rs.getDate(3));
            Assertions.assertNotNull(rs.getDate("D"));
            Assertions.assertNotNull(rs.getDate(3, Calendar.getInstance()));
            Assertions.assertNotNull(rs.getDate("D", Calendar.getInstance()));
            Assertions.assertEquals(10.5, rs.getObject(1, Double.class));
            Assertions.assertEquals(10.5, rs.getObject("N", Double.class));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                    () -> rs.getTimestamp(1, Calendar.getInstance()));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                    () -> rs.getTimestamp("N", Calendar.getInstance()));
            Assertions.assertThrows(SQLException.class, () -> rs.getString("NO_COL"));

            rs.updateNull(1);
            rs.updateNull("N");
            rs.updateString(2, "updated");
            rs.updateString("S", "updated2");
            rs.updateObject(1, "str");
            rs.updateObject(1, "chars".toCharArray());
            rs.updateObject(1, Double.NaN);
            rs.updateObject(1, Double.POSITIVE_INFINITY);
            rs.updateObject(1, Double.NEGATIVE_INFINITY);
            rs.updateObject(1, Double.valueOf(2.5));
            rs.updateObject(1, Integer.valueOf(3));
            rs.updateObject(1, new java.util.Date());
            rs.updateObject(1, Boolean.TRUE);
            rs.updateObject(1, null);
            rs.updateObject("N", 9);
            Assertions.assertThrows(SQLException.class, () -> rs.updateObject(1, new Object()));

            rs.insertRow();
            rs.first();
            rs.last();
            rs.beforeFirst();
            rs.afterLast();
            Assertions.assertFalse(rs.next());
            rs.absolute(1);
            rs.previous();

            exerciseResultSetNyi(rs);
            Assertions.assertFalse(rs.isClosed());
            rs.close();
            Assertions.assertTrue(rs.isClosed());
        }
    }

    @Test
    void testStreamConnectionStatementPreparedStatementAndResultSetFull() throws Exception {
        String url = "jdbc:xls:classpath:/test.xlsx?readStreaming=true";
        try (Connection c = DriverManager.getConnection(url)) {
            exerciseConnectionNyi(c);
            Assertions.assertThrows(IllegalArgumentException.class,
                    () -> new com.sqlsheet.stream.XlsStreamStatement(null));

            try (Statement s = c.createStatement()) {
                Assertions.assertSame(c, s.getConnection());
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, s::getResultSet);
                Assertions.assertThrows(IllegalArgumentException.class, () -> s.executeQuery(null));
                Assertions.assertThrows(IllegalStateException.class,
                        () -> s.executeQuery("DROP TABLE \"2009\""));
                exerciseStreamStatementNyi(s);
                s.closeOnCompletion();
                Assertions.assertTrue(s.isCloseOnCompletion());
                Assertions.assertFalse(s.execute("SELECT * FROM \"2009\""));
                Assertions.assertEquals(-1, s.executeUpdate("SELECT * FROM \"2009\""));
            }

            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT * FROM \"2009\"", ResultSet.TYPE_FORWARD_ONLY, ResultSet.CONCUR_READ_ONLY)) {
                exercisePreparedStatementSetters(ps);
                Assertions.assertThrows(SQLException.class, ps::addBatch);
                Assertions.assertEquals(-1, ps.executeUpdate());
            }

            try (Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery("SELECT * FROM \"2009\"")) {
                rs.isBeforeFirst();
                Assertions.assertTrue(rs.next());
                rs.isFirst();
                Assertions.assertTrue(rs.getRow() >= 1);
                Assertions.assertTrue(rs.isLast());
                Assertions.assertTrue(rs.isAfterLast());
                Assertions.assertTrue(rs.absolute(1));
                Assertions.assertTrue(rs.first());
                Assertions.assertTrue(rs.last());
                rs.beforeFirst();
                rs.afterLast();
                Assertions.assertNotNull(rs.getBigDecimal("RCol1"));
                Assertions.assertNotNull(rs.getBigDecimal("RCol1", 2));
                Assertions.assertNotNull(rs.getDate("RCol3"));
                Assertions.assertNotNull(rs.getDate("RCol3", Calendar.getInstance()));
                Assertions.assertNotNull(rs.getDate(3, Calendar.getInstance()));
                Assertions.assertNotNull(rs.getDouble("RCol1"));
                Assertions.assertEquals(11, rs.getByte("RCol1"));
                Assertions.assertEquals(11f, rs.getFloat("RCol1"));
                Assertions.assertEquals(11, rs.getInt("RCol1"));
                Assertions.assertEquals(11L, rs.getLong("RCol1"));
                Assertions.assertEquals((short) 11, rs.getShort("RCol1"));
                Assertions.assertNotNull(rs.getObject("RCol1"));
                Assertions.assertNotNull(rs.getObject(1, Double.class));
                Assertions.assertNotNull(rs.getObject("RCol1", Double.class));
                Assertions.assertNotNull(rs.getString("RCol2"));
                Assertions.assertNotNull(rs.getTimestamp("RCol3"));
                Assertions.assertThrows(SQLException.class, () -> rs.getString("NO_COL"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                        () -> rs.getTimestamp(1, Calendar.getInstance()));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class,
                        () -> rs.getTimestamp("RCol1", Calendar.getInstance()));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.setFetchDirection(0));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.setFetchSize(0));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToInsertRow);
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::insertRow);
                Assertions.assertEquals(0, rs.findColumn("RCol1"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBoolean(1, true));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBoolean("A", true));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateByte(1, (byte) 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateByte("A", (byte) 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDouble(1, 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDouble("A", 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateFloat(1, 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateFloat("A", 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateInt(1, 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateInt("A", 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateLong(1, 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateLong("A", 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull(1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull("A"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject(1, "x"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject("A", "x"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateShort(1, (short) 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateShort("A", (short) 1));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString(1, "x"));
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString("A", "x"));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertFalse(rs.isClosed());
                exerciseResultSetNyi(rs);
                rs.close();
            }
        }
    }

    private static void exerciseStreamStatementNyi(Statement s) throws SQLException {
        exerciseStatementNyi(s);
        Assertions.assertThrows(SQLException.class, () -> s.addBatch("s"));
        Assertions.assertThrows(SQLException.class, s::clearBatch);
        Assertions.assertThrows(SQLException.class, s::executeBatch);
        Assertions.assertEquals(ResultSet.CONCUR_READ_ONLY, s.getResultSetConcurrency());
        Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, s.getResultSetType());
        Assertions.assertEquals(ResultSet.CLOSE_CURSORS_AT_COMMIT, s.getResultSetHoldability());
    }

    @Test
    void testResultSetImplUnsupportedMethods() throws SQLException {
        ResultSetImpl rs = new ResultSetImpl(new Object[] {"A", String.class});
        rs.addRow("v");
        Assertions.assertTrue(rs.next());
        Assertions.assertEquals(ResultSet.FETCH_UNKNOWN, rs.getFetchDirection());
        rs.setFetchDirection(ResultSet.FETCH_FORWARD);
        Assertions.assertNull(rs.getStatement());
        Assertions.assertFalse(rs.isClosed());

        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBytes(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBytes("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getAsciiStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getAsciiStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getUnicodeStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getUnicodeStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBinaryStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getBinaryStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getWarnings);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::clearWarnings);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getCursorName);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getMetaData);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getCharacterStream(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getCharacterStream("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getFetchSize);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.setFetchSize(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getType);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::getConcurrency);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowUpdated);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowInserted);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::rowDeleted);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBoolean(1, true));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBoolean("A", true));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateByte(1, (byte) 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateByte("A", (byte) 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateShort(1, (short) 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateShort("A", (short) 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateInt(1, 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateInt("A", 1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateLong(1, 1L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateLong("A", 1L));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateFloat(1, 1f));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateFloat("A", 1f));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDouble(1, 1d));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDouble("A", 1d));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBigDecimal(1, BigDecimal.ONE));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBigDecimal("A", BigDecimal.ONE));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString(1, "s"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString("A", "s"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBytes(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBytes("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDate(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateDate("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTime(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTime("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTimestamp(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateTimestamp("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateAsciiStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateBinaryStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateCharacterStream("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject(1, null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject("A", null, 0));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::insertRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::updateRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::deleteRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::refreshRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::cancelRowUpdates);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToInsertRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToCurrentRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getDate(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getDate("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTime("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTimestamp(1, null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTimestamp("A", null));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getObject(1, String.class));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getObject("A", String.class));
    }
}
