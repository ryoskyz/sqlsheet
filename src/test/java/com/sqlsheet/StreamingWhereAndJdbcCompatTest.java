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

import com.sqlsheet.xlsb.XlsbCodecTest;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for PR B: streaming WHERE/LIMIT/OFFSET (#41) and JDBC compatibility (#38). */
class StreamingWhereAndJdbcCompatTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String url(String scheme, String name) {
        return scheme + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private static void seedWorkbook(String jdbcUrl) throws SQLException {
        try (Connection c = DriverManager.getConnection(jdbcUrl);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (ID INT, NAME VARCHAR(32), ACTIVE BOOLEAN, DT DATE)");
            try (PreparedStatement ps = c.prepareStatement(
                    "INSERT INTO T (ID, NAME, ACTIVE, DT) VALUES (?, ?, ?, ?)")) {
                Object[][] rows = {
                        {1, "alpha", true, Date.valueOf("2026-01-01")},
                        {2, "beta", false, Date.valueOf("2026-02-01")},
                        {3, "alphabet", true, Date.valueOf("2026-03-01")},
                        {4, null, true, Date.valueOf("2026-04-01")},
                        {5, "gamma", false, Date.valueOf("2026-05-01")}
                };
                for (Object[] r : rows) {
                    ps.setInt(1, (Integer) r[0]);
                    ps.setString(2, (String) r[1]);
                    ps.setBoolean(3, (Boolean) r[2]);
                    ps.setDate(4, (Date) r[3]);
                    ps.executeUpdate();
                }
            }
        }
    }

    private static List<Integer> readIds(ResultSet rs) throws SQLException {
        List<Integer> ids = new ArrayList<>();
        while (rs.next()) {
            ids.add(rs.getInt(1));
        }
        return ids;
    }

    @Test
    void testXlsxStreamingWhereLimitOffsetAndCompat() throws SQLException {
        String base = url("jdbc:xls:file:", "stream_filter.xlsx");
        seedWorkbook(base);

        try (Connection c = DriverManager.getConnection(base + "?readStreaming=true");
                Statement s = c.createStatement()) {
            Assertions.assertTrue(c.isValid(5));
            Assertions.assertThrows(SQLException.class, () -> c.isValid(-1));
            c.setReadOnly(true);
            Assertions.assertThrows(SQLException.class, () -> c.setReadOnly(false));
            Assertions.assertNull(c.getClientInfo("app"));
            Assertions.assertTrue(c.getClientInfo().isEmpty());
            Assertions.assertEquals(ResultSet.TYPE_FORWARD_ONLY, s.getResultSetType());
            Assertions.assertEquals(ResultSet.CONCUR_READ_ONLY, s.getResultSetConcurrency());
            Assertions.assertEquals(ResultSet.CLOSE_CURSORS_AT_COMMIT, s.getResultSetHoldability());

            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE ACTIVE = true AND ID >= 1")) {
                Assertions.assertEquals(0, rs.findColumn("ID"));
                Assertions.assertEquals(List.of(1, 3, 4), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME LIKE 'alpha%' LIMIT 1 OFFSET 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3, rs.getInt(1));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertEquals("alphabet", rs.getString(2));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertNotNull(rs.getObject(2));
                Assertions.assertFalse(rs.wasNull());
                Assertions.assertFalse(rs.next());
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE ID = 4")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getString(2));
                Assertions.assertTrue(rs.wasNull());
                Assertions.assertNull(rs.getObject(2));
                Assertions.assertTrue(rs.wasNull());
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE DT >= {d '2026-03-01'}")) {
                Assertions.assertEquals(List.of(3, 4, 5), readIds(rs));
            }
            try (PreparedStatement ps = c.prepareStatement("SELECT * FROM T WHERE ID BETWEEN ? AND ?")) {
                ps.setInt(1, 2);
                ps.setInt(2, 4);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertEquals(List.of(2, 3, 4), readIds(rs));
                }
            }
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT * FROM T ORDER BY ID"));
        }

        try (Connection c = DriverManager.getConnection(base)) {
            c.setReadOnly(false);
            c.setReadOnly(true);
            Assertions.assertTrue(c.isReadOnly());
            c.setReadOnly(false);
            Assertions.assertFalse(c.isReadOnly());
            c.close();
            Assertions.assertFalse(c.isValid(0));
            Assertions.assertThrows(SQLException.class, () -> c.getClientInfo("app"));
        }
    }

    @Test
    void testRowStreamFormatsWhereLimitMetaDataAndPreparedStatement() throws SQLException {
        String[] urls = {
                url("jdbc:xls:file:", "rs_filter.xls"),
                url("jdbc:ods:file:", "rs_filter.ods")
        };
        for (String base : urls) {
            seedWorkbook(base);
            try (Connection c = DriverManager.getConnection(base + "?readStreaming=true");
                    Statement s = c.createStatement()) {
                DatabaseMetaData md = c.getMetaData();
                List<String> tables = new ArrayList<>();
                try (ResultSet trs = md.getTables(null, null, "%", new String[] {"TABLE"})) {
                    while (trs.next()) {
                        tables.add(trs.getString("TABLE_NAME"));
                    }
                }
                Assertions.assertEquals(List.of("T"), tables);

                // Non-TABLE type returns empty
                try (ResultSet trs = md.getTables(null, null, "%", new String[] {"VIEW"})) {
                    Assertions.assertFalse(trs.next());
                }

                List<String> cols = new ArrayList<>();
                try (ResultSet crs = md.getColumns(null, null, "T", "%")) {
                    while (crs.next()) {
                        cols.add(crs.getString("COLUMN_NAME"));
                    }
                }
                Assertions.assertEquals(List.of("ID", "NAME", "ACTIVE", "DT"), cols);

                try (ResultSet crs = md.getColumns(null, "NO_MATCH", "T", "%")) {
                    Assertions.assertFalse(crs.next());
                }

                try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE ACTIVE = true LIMIT 2 OFFSET 1")) {
                    Assertions.assertEquals(List.of(3, 4), readIds(rs));
                }

                try (PreparedStatement ps =
                        c.prepareStatement("SELECT * FROM T WHERE DT = ? AND ID >= ?")) {
                    Assertions.assertEquals(4, ps.getMetaData().getColumnCount());
                    ps.setDate(1, Date.valueOf("2026-03-01"));
                    ps.setInt(2, 2);
                    try (ResultSet rs = ps.executeQuery()) {
                        Assertions.assertEquals(List.of(3), readIds(rs));
                    }
                }
            }
        }
    }

    @Test
    void testXlsbStreamingWhereAndMetaData() throws SQLException, IOException {
        Path xlsb = tempDir.resolve("sample.xlsb");
        Files.write(xlsb, XlsbCodecTest.buildSampleXlsbBytes());
        String url = "jdbc:xls:file:" + xlsb.toString().replace('\\', '/') + "?readStreaming=true";
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            DatabaseMetaData md = c.getMetaData();
            List<String> tables = new ArrayList<>();
            try (ResultSet trs = md.getTables(null, null, "%", null)) {
                while (trs.next()) {
                    tables.add(trs.getString("TABLE_NAME"));
                }
            }
            Assertions.assertFalse(tables.isEmpty());
            String firstTable = tables.get(0);
            try (ResultSet crs = md.getColumns(null, null, firstTable, "%")) {
                Assertions.assertTrue(crs.next());
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM \"" + firstTable + "\" LIMIT 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertFalse(rs.next());
            }
        }
    }
}
