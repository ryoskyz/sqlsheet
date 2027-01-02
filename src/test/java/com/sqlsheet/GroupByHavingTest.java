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

import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code GROUP BY} and {@code HAVING} queries.
 */
class GroupByHavingTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.endsWith(".ods") ? "jdbc:ods:" + path : "jdbc:xls:" + path;
    }

    private void seed(String url) throws SQLException {
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE SALES (DEPT VARCHAR(20), TAG VARCHAR(20), AMT DOUBLE, DT DATE)");
            s.execute("INSERT INTO SALES VALUES ('ENG', 'a', 100.0, DATE '2026-01-10')");
            s.execute("INSERT INTO SALES VALUES ('ENG', 'b', 50.0, DATE '2026-01-20')");
            s.execute("INSERT INTO SALES VALUES ('ENG', 'a', 150.0, DATE '2026-02-05')");
            s.execute("INSERT INTO SALES VALUES ('HR', 'c', 80.0, DATE '2026-01-15')");
            s.execute("INSERT INTO SALES VALUES (NULL, 'n1', 10.0, DATE '2026-01-18')");
            s.execute("INSERT INTO SALES VALUES (NULL, 'n2', 20.0, DATE '2026-01-19')");
        }
    }

    @Test
    void testGroupByHavingOrderByLimitAcrossFormats() throws SQLException {
        for (String name : List.of("grp.xls", "grp.xlsx", "grp.ods")) {
            String url = fileUrl(name);
            seed(url);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                // Group by with NULL bucket, multiple aggregates, STRING_AGG, and ORDER BY alias
                try (ResultSet rs = s.executeQuery(
                        "SELECT DEPT, COUNT(*) AS CNT, SUM(AMT) AS TOTAL, "
                                + "STRING_AGG(DISTINCT TAG, ',') AS TAGS "
                                + "FROM SALES GROUP BY DEPT ORDER BY TOTAL DESC NULLS LAST")) {
                    ResultSetMetaData md = rs.getMetaData();
                    Assertions.assertEquals(4, md.getColumnCount());
                    Assertions.assertEquals("DEPT", md.getColumnLabel(1));
                    Assertions.assertEquals(Types.BIGINT, md.getColumnType(2));
                    Assertions.assertEquals(Types.DOUBLE, md.getColumnType(3));
                    Assertions.assertEquals(Types.VARCHAR, md.getColumnType(4));

                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals("ENG", rs.getString(1));
                    Assertions.assertEquals(3L, rs.getLong(2));
                    Assertions.assertEquals(300.0, rs.getDouble(3), 1e-9);
                    Assertions.assertEquals("a,b", rs.getString(4));

                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals("HR", rs.getString(1));
                    Assertions.assertEquals(1L, rs.getLong(2));
                    Assertions.assertEquals(80.0, rs.getDouble(3), 1e-9);

                    Assertions.assertTrue(rs.next());
                    Assertions.assertNull(rs.getObject(1));
                    Assertions.assertTrue(rs.wasNull());
                    Assertions.assertEquals(2L, rs.getLong(2));
                    Assertions.assertEquals(30.0, rs.getDouble(3), 1e-9);
                    Assertions.assertFalse(rs.next());
                }

                // HAVING with aggregate comparison + GROUP BY expression (YEAR, MONTH) + LIMIT/OFFSET
                try (ResultSet rs = s.executeQuery(
                        "SELECT YEAR(DT) AS Y, MONTH(DT) AS M, SUM(AMT) AS TOTAL "
                                + "FROM SALES WHERE DEPT IS NOT NULL "
                                + "GROUP BY YEAR(DT), MONTH(DT) "
                                + "HAVING SUM(AMT) >= 150.0 "
                                + "ORDER BY 2 ASC LIMIT 1 OFFSET 0")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2026L, rs.getLong(1));
                    Assertions.assertEquals(1L, rs.getLong(2));
                    Assertions.assertEquals(230.0, rs.getDouble(3), 1e-9);
                    Assertions.assertFalse(rs.next());
                }

                // HAVING without GROUP BY (matching and non-matching)
                try (ResultSet rs = s.executeQuery(
                        "SELECT COUNT(*) AS C FROM SALES HAVING COUNT(*) >= 6")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(6L, rs.getLong(1));
                    Assertions.assertFalse(rs.next());
                }
                try (ResultSet rs = s.executeQuery(
                        "SELECT COUNT(*) AS C FROM SALES HAVING COUNT(*) > 100")) {
                    Assertions.assertFalse(rs.next());
                }

                // HAVING referencing group key + ORDER BY aggregate expression
                try (ResultSet rs = s.executeQuery(
                        "SELECT DEPT, AVG(AMT) AS A FROM SALES "
                                + "GROUP BY DEPT HAVING DEPT = 'ENG' OR COUNT(*) = 2 "
                                + "ORDER BY SUM(AMT) ASC")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertNull(rs.getObject(1));
                    Assertions.assertEquals(15.0, rs.getDouble(2), 1e-9);
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals("ENG", rs.getString(1));
                    Assertions.assertEquals(100.0, rs.getDouble(2), 1e-9);
                    Assertions.assertFalse(rs.next());
                }

                // SELECT ... INTO with GROUP BY
                Assertions.assertEquals(
                        3,
                        s.executeUpdate(
                                "SELECT DEPT, SUM(AMT) AS TOTAL INTO DEPT_SUM FROM SALES GROUP BY DEPT"));
                try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM DEPT_SUM")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(3L, rs.getLong(1));
                }
            }
        }
    }

    @Test
    void testRejectionsAndStreamingUnsupported() throws SQLException {
        String url = fileUrl("grp_err.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT DEPT, TAG, COUNT(*) FROM SALES GROUP BY DEPT"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT DEPT, COUNT(*) FROM SALES GROUP BY DEPT HAVING TAG = 'a'"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT DISTINCT DEPT, COUNT(*) FROM SALES GROUP BY DEPT"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT DEPT, COUNT(*) FROM SALES GROUP BY DEPT ORDER BY 5"));
        }

        // Streaming keeps rejecting GROUP BY / HAVING
        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT DEPT, COUNT(*) FROM SALES GROUP BY DEPT"));
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT COUNT(*) FROM SALES HAVING COUNT(*) > 0"));
        }
    }

    @Test
    void testGroupedResultSetCursorTypedGettersAndOrderEdges() throws SQLException {
        String url = fileUrl("grp_cursor.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            // Test scrolling cursor and metadata on multi-row grouped ResultSet
            try (ResultSet rs = s.executeQuery(
                    "SELECT DEPT, SUM(AMT) AS TOTAL, COUNT(*) AS CNT "
                            + "FROM SALES GROUP BY DEPT ORDER BY TOTAL DESC")) {
                Assertions.assertTrue(rs.isBeforeFirst());
                Assertions.assertFalse(rs.isAfterLast());
                Assertions.assertEquals(0, rs.getRow());
                Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, rs.getType());
                Assertions.assertEquals(ResultSet.FETCH_FORWARD, rs.getFetchDirection());
                Assertions.assertEquals(0, rs.getFetchSize());
                rs.setFetchSize(10);
                Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
                Assertions.assertFalse(rs.previous());
                Assertions.assertTrue(rs.first());
                Assertions.assertTrue(rs.isFirst());
                Assertions.assertEquals(1, rs.getRow());
                Assertions.assertEquals("ENG", rs.getString(1));
                Assertions.assertEquals(300, rs.getInt(2));
                Assertions.assertEquals(300.0f, rs.getFloat(2), 1e-4f);
                Assertions.assertEquals((byte) 3, rs.getByte(3));
                Assertions.assertEquals((short) 3, rs.getShort(3));
                Assertions.assertTrue(rs.getBoolean(3));
                Assertions.assertEquals(3, rs.getBigDecimal(3).intValue());
                Assertions.assertThrows(SQLException.class, () -> rs.getObject(99));
                Assertions.assertThrows(
                        SQLException.class, () -> rs.getObject("NO_SUCH_COL"));
                Assertions.assertEquals(3L, rs.getLong("CNT"));
                Assertions.assertTrue(rs.last());
                Assertions.assertTrue(rs.isLast());
                Assertions.assertTrue(rs.previous());
                Assertions.assertTrue(rs.absolute(1));
                Assertions.assertTrue(rs.absolute(-1));
                Assertions.assertFalse(rs.absolute(10));
                Assertions.assertTrue(rs.isAfterLast());
                rs.beforeFirst();
                Assertions.assertTrue(rs.isBeforeFirst());
                rs.afterLast();
                Assertions.assertTrue(rs.isAfterLast());
            }

            // Empty grouped result cursor edges
            try (ResultSet rs = s.executeQuery(
                    "SELECT DEPT, COUNT(*) AS CNT FROM SALES "
                            + "WHERE DEPT = 'NONE' GROUP BY DEPT")) {
                Assertions.assertFalse(rs.first());
                Assertions.assertFalse(rs.last());
                Assertions.assertFalse(rs.isFirst());
                Assertions.assertFalse(rs.isLast());
                Assertions.assertFalse(rs.next());
            }

            // ORDER BY group key expression not in SELECT list
            try (ResultSet rs = s.executeQuery(
                    "SELECT COUNT(*) AS C FROM SALES GROUP BY DEPT ORDER BY DEPT ASC NULLS FIRST")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2L, rs.getLong(1));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3L, rs.getLong(1));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1L, rs.getLong(1));
            }
        }
    }
}
