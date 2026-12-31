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

import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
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
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for SELECT column projection / AS aliases (#48) and SELECT DISTINCT (#49). */
class SqlProjectionAndDistinctTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String url(String scheme, String name) {
        return scheme + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private static void seed(String jdbcUrl) throws SQLException {
        try (Connection c = DriverManager.getConnection(jdbcUrl);
                Statement s = c.createStatement()) {
            s.executeUpdate(
                    "CREATE TABLE T (ID INT, GRP VARCHAR(16), NAME VARCHAR(32), ACTIVE BOOLEAN, DT DATE)");
            try (PreparedStatement ps = c.prepareStatement(
                    "INSERT INTO T (ID, GRP, NAME, ACTIVE, DT) VALUES (?, ?, ?, ?, ?)")) {
                Object[][] rows = {
                        {1, "a", "alpha", true, Date.valueOf("2026-01-01")},
                        {2, "a", "beta", true, Date.valueOf("2026-01-02")},
                        {3, "b", "gamma", false, Date.valueOf("2026-01-03")},
                        {1, "a", "alpha", true, Date.valueOf("2026-01-01")},
                        {4, null, "delta", false, Date.valueOf("2026-01-04")}
                };
                for (Object[] r : rows) {
                    ps.setInt(1, (Integer) r[0]);
                    ps.setString(2, (String) r[1]);
                    ps.setString(3, (String) r[2]);
                    ps.setBoolean(4, (Boolean) r[3]);
                    ps.setDate(5, (Date) r[4]);
                    ps.executeUpdate();
                }
            }
        }
    }

    private static List<String> readStrings(ResultSet rs, int col) throws SQLException {
        List<String> out = new ArrayList<>();
        while (rs.next()) {
            out.add(rs.getString(col));
        }
        return out;
    }

    @Test
    void testColumnProjectionAliasesAndDelegateMethods() throws SQLException {
        String xlsx = url("jdbc:xls:file:", "proj.xlsx");
        seed(xlsx);

        try (Connection c = DriverManager.getConnection(xlsx);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT NAME AS DISPLAY_NAME, ID AS ROW_ID, ACTIVE, DT FROM T ORDER BY 1")) {
                ResultSetMetaData md = rs.getMetaData();
                Assertions.assertEquals(4, md.getColumnCount());
                Assertions.assertEquals("NAME", md.getColumnName(1));
                Assertions.assertEquals("DISPLAY_NAME", md.getColumnLabel(1));
                Assertions.assertEquals("ID", md.getColumnName(2));
                Assertions.assertEquals("ROW_ID", md.getColumnLabel(2));
                Assertions.assertEquals(0, rs.findColumn("DISPLAY_NAME"));
                Assertions.assertEquals(0, rs.findColumn("NAME"));
                Assertions.assertThrows(SQLException.class, () -> rs.findColumn("MISSING"));

                Assertions.assertTrue(rs.isBeforeFirst());
                Assertions.assertTrue(rs.next());
                Assertions.assertTrue(rs.isFirst());
                Assertions.assertEquals(1, rs.getRow());
                Assertions.assertEquals("alpha", rs.getString("DISPLAY_NAME"));
                Assertions.assertEquals(1, rs.getInt("ROW_ID"));
                Assertions.assertEquals(1L, rs.getLong(2));
                Assertions.assertEquals((short) 1, rs.getShort(2));
                Assertions.assertEquals((byte) 1, rs.getByte(2));
                Assertions.assertEquals(1.0f, rs.getFloat(2), 1e-5f);
                Assertions.assertEquals(1.0d, rs.getDouble(2), 1e-9d);
                Assertions.assertEquals(1.0d, rs.getBigDecimal(2).doubleValue(), 1e-9d);
                Assertions.assertTrue(rs.getBoolean(3));
                Assertions.assertEquals(Date.valueOf("2026-01-01"), rs.getDate(4));
                Assertions.assertNotNull(rs.getTimestamp(4));
                Assertions.assertEquals("alpha", rs.getObject(1));
                Assertions.assertFalse(rs.wasNull());

                Assertions.assertEquals(ResultSet.TYPE_SCROLL_INSENSITIVE, rs.getType());
                Assertions.assertEquals(ResultSet.FETCH_UNKNOWN, rs.getFetchDirection());
                Assertions.assertEquals(0, rs.getFetchSize());
                rs.setFetchSize(10);
                Assertions.assertTrue(rs.absolute(1));
                Assertions.assertTrue(rs.first());
                Assertions.assertTrue(rs.last());
                Assertions.assertTrue(rs.isLast());
                rs.afterLast();
                Assertions.assertTrue(rs.isAfterLast());
                rs.beforeFirst();
                Assertions.assertFalse(rs.previous());

                Assertions.assertThrows(SQLException.class, () -> rs.getString(0));
                Assertions.assertThrows(SQLException.class, () -> rs.getString(99));
                exerciseProjectedWrites(rs);
                rs.close();
                rs.close();
            }

            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT NO_SUCH FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT NAME FROM T ORDER BY 2"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT COUNT(*) FROM T"));
        }
    }

    private static void exerciseProjectedWrites(ResultSet rs) {
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::moveToInsertRow);
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, rs::insertRow);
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
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull(1));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateNull("A"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString(1, "x"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateString("A", "x"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject(1, "x"));
        Assertions.assertThrows(SQLFeatureNotSupportedException.class, () -> rs.updateObject("A", "x"));
    }

    @Test
    void testSelectDistinctAndStreamingBehavior() throws SQLException {
        String[] urls = {
                url("jdbc:xls:file:", "dist.xlsx"),
                url("jdbc:xls:file:", "dist.xls"),
                url("jdbc:ods:file:", "dist.ods")
        };
        for (String base : urls) {
            seed(base);
            try (Connection c = DriverManager.getConnection(base);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery("SELECT DISTINCT * FROM T")) {
                    Assertions.assertEquals(4, readStrings(rs, 1).size());
                }
                try (ResultSet rs = s.executeQuery(
                        "SELECT DISTINCT GRP FROM T ORDER BY GRP NULLS LAST")) {
                    List<String> groups = readStrings(rs, 1);
                    Assertions.assertEquals(3, groups.size());
                    Assertions.assertEquals("a", groups.get(0));
                    Assertions.assertEquals("b", groups.get(1));
                    Assertions.assertNull(groups.get(2));
                }
                try (ResultSet rs = s.executeQuery(
                        "SELECT DISTINCT GRP FROM T ORDER BY GRP NULLS LAST LIMIT 1 OFFSET 1")) {
                    Assertions.assertEquals(List.of("b"), readStrings(rs, 1));
                }
            }

            try (Connection sc = DriverManager.getConnection(base + "?readStreaming=true");
                    Statement ss = sc.createStatement()) {
                try (ResultSet rs = ss.executeQuery(
                        "SELECT NAME AS N FROM T WHERE ID = 2 LIMIT 1")) {
                    Assertions.assertEquals(List.of("beta"), readStrings(rs, 1));
                }
                Assertions.assertThrows(
                        SQLFeatureNotSupportedException.class,
                        () -> ss.executeQuery("SELECT DISTINCT GRP FROM T"));
            }
        }

        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT DISTINCT ON (A) A FROM T"));
        SelectStarStatement def = () -> "T";
        Assertions.assertTrue(def.getProjectedColumns().isEmpty());
        Assertions.assertFalse(def.isDistinct());
    }
}
