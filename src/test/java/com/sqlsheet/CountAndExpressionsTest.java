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
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code SELECT COUNT(*|expr)}, {@code UPPER}/{@code LOWER}/{@code TRIM}/{@code LENGTH} in {@code SELECT},
 * {@code WHERE}, and {@code ORDER BY}.
 */
class CountAndExpressionsTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.toLowerCase(Locale.ROOT).endsWith(".ods")
                ? "jdbc:ods:" + path
                : "jdbc:xls:" + path;
    }

    private void seedTable(String url) throws SQLException {
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(40))");
            s.execute("INSERT INTO T VALUES (1, '  alice  ')");
            s.execute("INSERT INTO T VALUES (2, 'Bob')");
            s.execute("INSERT INTO T VALUES (3, 'ALICE')");
            s.execute("INSERT INTO T VALUES (4, NULL)");
            s.execute("INSERT INTO T VALUES (5, 'carolina')");
        }
    }

    @Test
    void testCountAndSelectExpressionsRegularAndStreaming() throws SQLException {
        for (String name : List.of("ce.xls", "ce.xlsx", "ce.ods")) {
            String url = fileUrl(name);
            seedTable(url);
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    // COUNT(*) and COUNT(col) with WHERE
                    try (ResultSet rs = s.executeQuery("SELECT COUNT(*) AS CNT FROM T")) {
                        ResultSetMetaData md = rs.getMetaData();
                        Assertions.assertEquals(1, md.getColumnCount());
                        Assertions.assertEquals("CNT", md.getColumnLabel(1));
                        Assertions.assertEquals(Types.BIGINT, md.getColumnType(1));
                        Assertions.assertEquals("BIGINT", md.getColumnTypeName(1));
                        Assertions.assertEquals(Long.class.getName(), md.getColumnClassName(1));
                        Assertions.assertTrue(rs.isBeforeFirst());
                        Assertions.assertTrue(rs.next());
                        Assertions.assertTrue(rs.isFirst());
                        Assertions.assertTrue(rs.isLast());
                        Assertions.assertEquals(1, rs.getRow());
                        Assertions.assertEquals(5L, rs.getLong(1));
                        Assertions.assertEquals(5, rs.getInt("CNT"));
                        Assertions.assertEquals(5, rs.getShort(1));
                        Assertions.assertEquals(5, rs.getByte(1));
                        Assertions.assertEquals(5.0, rs.getDouble(1), 1e-9);
                        Assertions.assertEquals(5.0f, rs.getFloat(1), 1e-6);
                        Assertions.assertEquals(BigDecimal.valueOf(5), rs.getBigDecimal(1));
                        Assertions.assertEquals("5", rs.getString(1));
                        Assertions.assertTrue(rs.getBoolean(1));
                        Assertions.assertEquals(5L, rs.getObject(1));
                        Assertions.assertFalse(rs.wasNull());
                        Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, rs.getType());
                        Assertions.assertThrows(SQLException.class, () -> rs.getLong(2));
                        Assertions.assertThrows(
                                SQLFeatureNotSupportedException.class, () -> rs.getDate(1));
                        Assertions.assertThrows(
                                SQLFeatureNotSupportedException.class, () -> rs.getTimestamp(1));
                        Assertions.assertThrows(
                                SQLFeatureNotSupportedException.class, rs::moveToInsertRow);
                        Assertions.assertThrows(
                                SQLFeatureNotSupportedException.class, rs::insertRow);
                        Assertions.assertFalse(rs.next());
                        Assertions.assertTrue(rs.isAfterLast());
                        Assertions.assertThrows(SQLException.class, () -> rs.getLong(1));
                        rs.beforeFirst();
                        Assertions.assertTrue(rs.isBeforeFirst());
                        rs.afterLast();
                        Assertions.assertTrue(rs.isAfterLast());
                    }

                    try (ResultSet rs = s.executeQuery("SELECT COUNT(NAME) FROM T")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertEquals(4L, rs.getLong(1));
                    }
                    try (PreparedStatement ps =
                            c.prepareStatement("SELECT COUNT(*) FROM T WHERE ID >= ?")) {
                        ps.setInt(1, 3);
                        try (ResultSet rs = ps.executeQuery()) {
                            Assertions.assertTrue(rs.next());
                            Assertions.assertEquals(3L, rs.getLong(1));
                        }
                    }

                    // SELECT projection expressions + LENGTH in WHERE
                    try (ResultSet rs = s.executeQuery(
                            "SELECT ID, UPPER(TRIM(NAME)) AS CLEAN, LOWER(NAME) AS LOW, "
                                    + "LENGTH(TRIM(NAME)) AS LEN FROM T WHERE LENGTH(TRIM(NAME)) >= 3")) {
                        List<String> clean = new ArrayList<>();
                        List<Integer> lens = new ArrayList<>();
                        while (rs.next()) {
                            clean.add(rs.getString("CLEAN"));
                            lens.add(rs.getInt("LEN"));
                            Assertions.assertNotNull(rs.getString("LOW"));
                            Assertions.assertFalse(rs.wasNull());
                        }
                        Assertions.assertEquals(List.of("ALICE", "BOB", "ALICE", "CAROLINA"), clean);
                        Assertions.assertEquals(List.of(5, 3, 5, 8), lens);
                    }

                    // NULL propagation on projected expression
                    try (ResultSet rs = s.executeQuery(
                            "SELECT UPPER(NAME) AS U, LENGTH(NAME) AS L FROM T WHERE ID = 4")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertNull(rs.getString("U"));
                        Assertions.assertTrue(rs.wasNull());
                        Assertions.assertEquals(0L, rs.getLong("L"));
                        Assertions.assertTrue(rs.wasNull());
                        Assertions.assertEquals(0, rs.getInt("L"));
                        Assertions.assertNull(rs.getObject("U"));
                    }
                }
            }
        }
    }

    @Test
    void testOrderByDistinctMetaDataAndRejections() throws SQLException {
        String url = fileUrl("ord_expr.xlsx");
        seedTable(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            // ORDER BY expression
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID FROM T ORDER BY LENGTH(TRIM(NAME)) DESC, UPPER(TRIM(NAME)) ASC NULLS FIRST")) {
                List<Integer> ids = new ArrayList<>();
                while (rs.next()) {
                    ids.add(rs.getInt(1));
                }
                Assertions.assertEquals(List.of(4, 5, 1, 3, 2), ids);
            }

            // SELECT DISTINCT with expression
            try (ResultSet rs = s.executeQuery(
                    "SELECT DISTINCT UPPER(TRIM(NAME)) AS U FROM T ORDER BY UPPER(TRIM(NAME)) ASC NULLS LAST")) {
                List<String> vals = new ArrayList<>();
                while (rs.next()) {
                    vals.add(rs.getString("U"));
                }
                List<String> expected = new ArrayList<>();
                expected.add("ALICE");
                expected.add("BOB");
                expected.add("CAROLINA");
                expected.add(null);
                Assertions.assertEquals(expected, vals);
            }

            // PreparedStatement metadata for COUNT(*)
            try (PreparedStatement ps = c.prepareStatement("SELECT COUNT(*) AS CNT FROM T")) {
                Assertions.assertEquals(1, ps.getMetaData().getColumnCount());
                Assertions.assertEquals("CNT", ps.getMetaData().getColumnLabel(1));
                Assertions.assertEquals(Types.BIGINT, ps.getMetaData().getColumnType(1));
            }

            // Rejections
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT COUNT(DISTINCT NAME) FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT DISTINCT COUNT(*) FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT COUNT(*), ID FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT SUM(ID) FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT COUNT(ID, NAME) FROM T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT UPPER(NAME) AS U FROM T ORDER BY 1"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT ID + 1 FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT ID FROM T ORDER BY ID + 1"));
        }

        // Direct SingleRowCountResultSet edge checks
        try (SingleRowCountResultSet zero = new SingleRowCountResultSet("", 0L)) {
            Assertions.assertTrue(zero.next());
            Assertions.assertFalse(zero.getBoolean(1));
            Assertions.assertFalse(zero.next());
            Assertions.assertTrue(zero.previous());
            Assertions.assertFalse(zero.previous());
            Assertions.assertTrue(zero.first());
            Assertions.assertTrue(zero.last());
            Assertions.assertTrue(zero.absolute(1));
            Assertions.assertTrue(zero.absolute(-1));
            Assertions.assertFalse(zero.absolute(0));
            Assertions.assertFalse(zero.absolute(2));
            Assertions.assertEquals(ResultSet.FETCH_FORWARD, zero.getFetchDirection());
            Assertions.assertEquals(0, zero.getFetchSize());
            zero.setFetchSize(10);
            Assertions.assertEquals(0, zero.findColumn("COUNT(*)"));
            Assertions.assertThrows(SQLException.class, () -> zero.findColumn("OTHER"));
            ResultSetMetaData zmd = zero.getMetaData();
            Assertions.assertThrows(SQLException.class, () -> zmd.getColumnType(2));
            Assertions.assertThrows(SQLException.class, () -> zmd.getColumnTypeName(2));
            Assertions.assertThrows(SQLException.class, () -> zmd.getColumnClassName(2));
            Assertions.assertSame(zmd, zero.resultSetMetaData());
        }

        // Mixed SELECT DISTINCT with plain column and expression + ProjectedResultSet index bounds
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT DISTINCT ID, UPPER(TRIM(NAME)) AS U FROM T")) {
                Assertions.assertEquals(2, rs.getMetaData().getColumnCount());
                Assertions.assertTrue(rs.next());
                Assertions.assertThrows(SQLException.class, () -> rs.getDouble(2));
                Assertions.assertThrows(SQLException.class, () -> rs.getString(3));
            }
            try (ResultSet rs = s.executeQuery("SELECT UPPER(NAME) AS U FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertThrows(SQLException.class, () -> rs.getString(0));
            }
            try (ResultSet rs = s.executeQuery("SELECT UPPER(NAME) FROM T")) {
                Assertions.assertEquals("UPPER(NAME)", rs.getMetaData().getColumnLabel(1));
                Assertions.assertTrue(rs.next());
                Assertions.assertNotNull(rs.getString("UPPER(NAME)"));
            }
            try (ResultSet rs = s.executeQuery("SELECT DISTINCT * FROM T")) {
                int rows = 0;
                while (rs.next()) {
                    rows++;
                }
                Assertions.assertEquals(5, rows);
            }
            // ORDER BY plain column + expression and non-streaming COUNT with WHERE
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM T WHERE NAME IS NULL")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1L, rs.getLong(1));
            }
            try (ResultSet rs = s.executeQuery("SELECT UPPER(NAME) AS U FROM T WHERE ID = 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("  ALICE  ", rs.getObject(1));
                Assertions.assertThrows(SQLException.class, () -> rs.getObject(2));
            }
            try (ResultSet rs = s.executeQuery(
                    "SELECT COUNT(TRIM(NAME)) FROM T WHERE LENGTH(TRIM(NAME)) > 3")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3L, rs.getLong(1));
            }
            // TrimFunction syntax in SELECT and ORDER BY
            try (ResultSet rs = s.executeQuery(
                    "SELECT TRIM(LEADING FROM NAME) AS L, TRIM(TRAILING FROM NAME) AS R "
                            + "FROM T WHERE ID = 1 ORDER BY TRIM(BOTH FROM NAME)")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("alice  ", rs.getString("L"));
                Assertions.assertEquals("  alice", rs.getString("R"));
            }
            // Empty table COUNT(*)
            s.execute("CREATE TABLE EMPTY_T (ID INT, NAME VARCHAR(10))");
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM EMPTY_T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(0L, rs.getLong(1));
            }
            // Closed XlsStreamResultSet/ProjectedResultSet and invalid expression read
            ResultSet throwingDelegate = (ResultSet) java.lang.reflect.Proxy.newProxyInstance(
                    ResultSet.class.getClassLoader(),
                    new Class<?>[] {ResultSet.class},
                    (proxy, method, args) -> {
                        if ("getMetaData".equals(method.getName())) {
                            return new SingleRowCountResultSet("NAME", 0L).getMetaData();
                        }
                        if ("getStatement".equals(method.getName())) {
                            return null;
                        }
                        if ("next".equals(method.getName())) {
                            return true;
                        }
                        if ("getObject".equals(method.getName())) {
                            throw new SQLException("boom");
                        }
                        return null;
                    });
            com.sqlsheet.parser.WherePredicate.ValueExpr nameUpper =
                    com.sqlsheet.parser.WherePredicate.ValueExpr.upper(
                            com.sqlsheet.parser.WherePredicate.ValueExpr.column("NAME"));
            List<com.sqlsheet.parser.SelectColumn> exprCols = List.of(
                    new com.sqlsheet.parser.SelectColumn(null, "U", nameUpper));
            ResultSet wrappedErr = ProjectedResultSet.wrapIfNeeded(throwingDelegate, exprCols);
            Assertions.assertThrows(IllegalStateException.class, () -> wrappedErr.getString(1));
            Assertions.assertThrows(
                    IllegalStateException.class,
                    () -> XlsStatement.countResultSetRows(throwingDelegate, nameUpper, List.of()));
            // Verify default SelectStarStatement COUNT methods and XlsDriver guard helpers
            com.sqlsheet.parser.SelectStarStatement dummy = () -> "T";
            Assertions.assertFalse(dummy.isCountQuery());
            Assertions.assertNull(dummy.getCountExpr());
            Assertions.assertEquals("COUNT(*)", dummy.getCountLabel());
            Assertions.assertThrows(java.io.IOException.class, () -> XlsDriver.openAllowedStream(null));
            Assertions.assertThrows(java.io.IOException.class, () -> XlsDriver.toSafeFile(null));
            Assertions.assertEquals(
                    "0.0.0", XlsDriver.loadDriverVersion(null, "META-INF/no-such.properties"));
            // Verify non-SELECT/expression OrderByItem edge cases
            com.sqlsheet.parser.OrderByItem exprItem = new com.sqlsheet.parser.OrderByItem(
                    nameUpper, true, com.sqlsheet.parser.OrderByItem.NullOrdering.NULLS_LAST);
            Assertions.assertSame(nameUpper, exprItem.getExpression());
            Assertions.assertNull(exprItem.getColumn());
            Assertions.assertEquals(0, exprItem.getColumnIndex());
            // Verify UnsupportedPreparedStatement.getMetaData default contract
            UnsupportedPreparedStatement defPs =
                    (UnsupportedPreparedStatement) java.lang.reflect.Proxy.newProxyInstance(
                            UnsupportedPreparedStatement.class.getClassLoader(),
                            new Class<?>[] {UnsupportedPreparedStatement.class},
                            java.lang.reflect.InvocationHandler::invokeDefault);
            Assertions.assertThrows(SQLFeatureNotSupportedException.class, defPs::getMetaData);
        }
    }
}
