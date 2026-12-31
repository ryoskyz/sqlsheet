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

import java.math.BigDecimal;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Timestamp;
import java.sql.Types;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code SUM}, {@code AVG}, {@code MIN}, {@code MAX}, {@code COUNT(DISTINCT)}, and multi-aggregates. */
class AggregateFunctionsTest {

    @TempDir
    Path tempDir;

    private Path createWorkbook(String name) throws Exception {
        Path file = tempDir.resolve(name);
        String scheme = name.endsWith(".ods") ? "jdbc:ods:" : "jdbc:xls:";
        try (Connection c = DriverManager.getConnection(scheme + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate(
                    "CREATE TABLE SALES(ID INT, GRP VARCHAR(16), AMT DOUBLE, ACTIVE BOOLEAN, DT DATE)");
            s.executeUpdate(
                    "INSERT INTO SALES(ID, GRP, AMT, ACTIVE, DT) VALUES"
                            + " (1, 'A', 10.5, TRUE, DATE '2026-01-01'),"
                            + " (2, 'B', 20.0, FALSE, DATE '2026-01-05'),"
                            + " (3, 'A', NULL, TRUE, DATE '2026-01-03'),"
                            + " (4, 'C', 29.5, TRUE, NULL)");
            s.executeUpdate("CREATE TABLE EMPTY_T(ID INT, AMT DOUBLE)");
        }
        return file;
    }

    @Test
    void testMultiAggregatesAndCountDistinct() throws Exception {
        Path xlsx = createWorkbook("sales.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            String sql = "SELECT COUNT(*) AS CNT, COUNT(AMT) AS NON_NULL, COUNT(DISTINCT GRP) AS DGRP,"
                    + " SUM(AMT) AS TOTAL, AVG(AMT) AS MEAN, MIN(AMT) AS MINA, MAX(AMT) AS MAXA,"
                    + " MIN(GRP) AS MING, MAX(GRP) AS MAXG, MIN(ACTIVE) AS MINB, MAX(DT) AS MAXD"
                    + " FROM SALES";
            try (ResultSet rs = s.executeQuery(sql)) {
                ResultSetMetaData md = rs.getMetaData();
                Assertions.assertEquals(11, md.getColumnCount());
                Assertions.assertEquals(Types.BIGINT, md.getColumnType(1));
                Assertions.assertEquals(Types.DOUBLE, md.getColumnType(4));
                Assertions.assertEquals("DOUBLE", md.getColumnTypeName(5));
                Assertions.assertEquals(Types.VARCHAR, md.getColumnType(8));
                Assertions.assertEquals(Types.BOOLEAN, md.getColumnType(10));
                Assertions.assertEquals(Types.DATE, md.getColumnType(11));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(4L, rs.getLong("CNT"));
                Assertions.assertEquals(3L, rs.getLong("NON_NULL"));
                Assertions.assertEquals(3L, rs.getLong("DGRP"));
                Assertions.assertEquals(60.0, rs.getDouble("TOTAL"), 1e-9);
                Assertions.assertEquals(20.0, rs.getDouble("MEAN"), 1e-9);
                Assertions.assertEquals(10.5, rs.getDouble("MINA"), 1e-9);
                Assertions.assertEquals(29.5, rs.getDouble("MAXA"), 1e-9);
                Assertions.assertEquals("A", rs.getString("MING"));
                Assertions.assertEquals("C", rs.getString("MAXG"));
                Assertions.assertFalse(rs.getBoolean("MINB"));
                Assertions.assertEquals(Date.valueOf("2026-01-05"), rs.getDate("MAXD"));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertEquals(BigDecimal.valueOf(60.0), rs.getBigDecimal("TOTAL"));
                Assertions.assertEquals(BigDecimal.valueOf(4L), rs.getBigDecimal("CNT"));
                Assertions.assertFalse(rs.next());
            }

            // PreparedStatement metadata & WHERE parameter binding
            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT COUNT(*) AS C, SUM(AMT) AS S, MIN(GRP) AS M FROM SALES WHERE AMT >= ?")) {
                ResultSetMetaData md = ps.getMetaData();
                Assertions.assertEquals(3, md.getColumnCount());
                Assertions.assertEquals(Types.BIGINT, md.getColumnType(1));
                Assertions.assertEquals(Types.DOUBLE, md.getColumnType(2));
                Assertions.assertEquals(Types.VARCHAR, md.getColumnType(3));
                ps.setDouble(1, 20.0);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2L, rs.getLong("C"));
                    Assertions.assertEquals(49.5, rs.getDouble("S"), 1e-9);
                    Assertions.assertEquals("B", rs.getString("M"));
                }
            }

            // Empty table returns 0 for COUNT and NULL for SUM/AVG/MIN/MAX
            try (ResultSet rs = s.executeQuery(
                    "SELECT COUNT(*) AS C, SUM(AMT) AS S, AVG(AMT) AS A, MIN(AMT) AS MI, MAX(AMT) AS MA"
                            + " FROM EMPTY_T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(0L, rs.getLong("C"));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertNull(rs.getObject("S"));
                Assertions.assertTrue(rs.wasNull());
                Assertions.assertEquals(0d, rs.getDouble("A"));
                Assertions.assertTrue(rs.wasNull());
                Assertions.assertNull(rs.getString("MI"));
                Assertions.assertNull(rs.getBigDecimal("MA"));
                Assertions.assertNull(rs.getDate("MA"));
                Assertions.assertNull(rs.getTimestamp("MA"));
                Assertions.assertFalse(rs.getBoolean("S"));
                Assertions.assertEquals((byte) 0, rs.getByte("S"));
                Assertions.assertEquals((short) 0, rs.getShort("S"));
                Assertions.assertEquals(0, rs.getInt("S"));
                Assertions.assertEquals(0L, rs.getLong("S"));
                Assertions.assertEquals(0f, rs.getFloat("S"));
            }

            // Non-numeric SUM/AVG fails cleanly
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT SUM(GRP) FROM SALES"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT AVG(GRP) FROM SALES"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT COUNT(DISTINCT *) FROM SALES"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT COUNT(*), ID FROM SALES"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT SUM(ID, AMT) FROM SALES"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT MAX(NO_SUCH) FROM SALES"));
        }
    }

    @Test
    void testStreamingAggregatesAcrossFormats() throws Exception {
        for (String name : new String[] {"s.xlsx", "s.xls", "s.ods"}) {
            Path file = createWorkbook(name);
            String scheme = name.endsWith(".ods") ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString() + "?readStreaming=true";
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery(
                        "SELECT COUNT(*) AS C, SUM(AMT) AS S, AVG(AMT) AS A, MIN(AMT) AS MI, MAX(AMT) AS MA"
                                + " FROM SALES")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(4L, rs.getLong("C"));
                    Assertions.assertEquals(60.0, rs.getDouble("S"), 1e-9);
                    Assertions.assertEquals(20.0, rs.getDouble("A"), 1e-9);
                    Assertions.assertEquals(10.5, rs.getDouble("MI"), 1e-9);
                    Assertions.assertEquals(29.5, rs.getDouble("MA"), 1e-9);
                    Assertions.assertFalse(rs.next());
                }
                Assertions.assertThrows(
                        SQLFeatureNotSupportedException.class,
                        () -> s.executeQuery("SELECT COUNT(DISTINCT GRP) FROM SALES"));
            }
        }
    }

    @Test
    void testSingleRowAggregateResultSetEdgeGetters() throws Exception {
        Timestamp ts = Timestamp.valueOf("2026-01-01 12:34:56");
        try (SingleRowAggregateResultSet rs = new SingleRowAggregateResultSet(
                new String[] {"B", "S", "TS", "BD"},
                new Object[] {Boolean.TRUE, "true", ts, new BigDecimal("12.5")},
                new int[] {Types.BOOLEAN, Types.VARCHAR, Types.TIMESTAMP, Types.DECIMAL},
                new String[] {"BOOLEAN", "VARCHAR", "TIMESTAMP", "DECIMAL"},
                new String[] {Boolean.class.getName(), String.class.getName(), Timestamp.class.getName(),
                        BigDecimal.class.getName()})) {
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean(1));
            Assertions.assertTrue(rs.getBoolean("S"));
            Assertions.assertEquals(ts, rs.getTimestamp("TS"));
            Assertions.assertEquals(new BigDecimal("12.5"), rs.getBigDecimal("BD"));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getDate("S"));
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.getTimestamp("S"));
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(5));
            Assertions.assertThrows(SQLException.class, () -> rs.findColumn("MISSING"));
            Assertions.assertThrows(SQLException.class, () -> rs.getMetaData().getColumnType(9));
            Assertions.assertNull(rs.getMetaData().getColumnLabel(9));
            // getBigDecimal on numeric string value
            try (SingleRowAggregateResultSet strNum = new SingleRowAggregateResultSet(
                    new String[] {"N"},
                    new Object[] {"42.25"},
                    new int[] {Types.VARCHAR},
                    new String[] {"VARCHAR"},
                    new String[] {String.class.getName()})) {
                Assertions.assertTrue(strNum.next());
                Assertions.assertEquals(new BigDecimal("42.25"), strNum.getBigDecimal(1));
            }
        }
        // Legacy SelectStarStatement fallback & countResultSetRows happy path
        com.sqlsheet.parser.SelectStarStatement legacy = new com.sqlsheet.parser.SelectStarStatement() {
            @Override
            public String getTable() {
                return "T";
            }

            @Override
            public boolean isCountQuery() {
                return true;
            }
        };
        Assertions.assertEquals(1, XlsStatement.resolveAggregateItems(legacy).size());
        Path xlsx = createWorkbook("count_happy.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + xlsx.toUri().toASCIIString());
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT AMT FROM SALES")) {
            Assertions.assertEquals(
                    3L,
                    XlsStatement.countResultSetRows(
                            rs, com.sqlsheet.parser.WherePredicate.ValueExpr.column("AMT"), java.util.List.of()));
        }
        // Non-SQL IllegalStateException propagation in evaluateAggregates
        ResultSet boomRs = (ResultSet) java.lang.reflect.Proxy.newProxyInstance(
                AggregateFunctionsTest.class.getClassLoader(),
                new Class<?>[] {ResultSet.class},
                (proxy, method, args) -> {
                    if ("getMetaData".equals(method.getName())) {
                        return new SingleRowCountResultSet("AMT", 0L).getMetaData();
                    }
                    if ("next".equals(method.getName())) {
                        throw new IllegalStateException("plain-ise");
                    }
                    return null;
                });
        Assertions.assertThrows(
                IllegalStateException.class,
                () -> XlsStatement.countResultSetRows(boomRs, null, java.util.List.of()));
        // Streaming & parser edge cases
        Assertions.assertThrows(
                SQLException.class,
                () -> new com.sqlsheet.parser.SqlSheetParser().parse("SELECT AVG(DISTINCT ID) FROM T"));
        Assertions.assertThrows(
                SQLException.class,
                () -> new com.sqlsheet.parser.SqlSheetParser().parse("SELECT MAX(*) FROM T"));
    }
}
