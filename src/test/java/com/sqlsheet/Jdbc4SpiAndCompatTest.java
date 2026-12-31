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
import java.sql.Driver;
import java.sql.DriverManager;
import java.sql.ParameterMetaData;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.sql.Types;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.ServiceLoader;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for JDBC 4.0 {@link ServiceLoader} discovery, {@code maxRows}, {@code updateCount}, warnings, and
 * {@link SimpleParameterMetaData}.
 */
class Jdbc4SpiAndCompatTest {

    @TempDir
    Path tempDir;

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.toLowerCase(Locale.ROOT).endsWith(".ods")
                ? "jdbc:ods:" + path
                : "jdbc:xls:" + path;
    }

    private List<Integer> readIds(ResultSet rs) throws SQLException {
        List<Integer> ids = new ArrayList<>();
        while (rs.next()) {
            ids.add(rs.getInt("ID"));
        }
        return ids;
    }

    @Test
    void testJdbc4ServiceLoaderRegistration() {
        boolean found = false;
        for (Driver driver : ServiceLoader.load(Driver.class)) {
            if (driver instanceof XlsDriver) {
                found = true;
                break;
            }
        }
        Assertions.assertTrue(found, "META-INF/services/java.sql.Driver must register XlsDriver");
    }

    @Test
    void testMaxRowsUpdateCountAndWarningsAcrossRegularAndStreaming() throws SQLException {
        for (String name : List.of("compat.xls", "compat.xlsx", "compat.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                Assertions.assertNull(s.getWarnings());
                s.clearWarnings();
                Assertions.assertEquals(-1, s.getUpdateCount());
                Assertions.assertEquals(0, s.getMaxRows());
                Assertions.assertThrows(SQLException.class, () -> s.setMaxRows(-1));

                Assertions.assertTrue(s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(20))"));
                Assertions.assertEquals(0, s.getUpdateCount());

                Assertions.assertTrue(
                        s.execute("INSERT INTO T VALUES (1, 'a'), (2, 'b'), (3, 'c'), (4, 'd')"));
                Assertions.assertEquals(4, s.getUpdateCount());

                Assertions.assertEquals(
                        2, s.executeUpdate("UPDATE T SET NAME = 'z' WHERE ID <= 2"));
                Assertions.assertEquals(2, s.getUpdateCount());

                Assertions.assertTrue(s.execute("DELETE FROM T WHERE ID = 4"));
                Assertions.assertEquals(1, s.getUpdateCount());

                Assertions.assertEquals(
                        1, s.executeUpdate("INSERT INTO T VALUES (4, 'd')"));
                Assertions.assertEquals(1, s.getUpdateCount());

                s.setMaxRows(2);
                Assertions.assertEquals(2, s.getMaxRows());
                try (ResultSet rs = s.executeQuery("SELECT ID FROM T")) {
                    Assertions.assertEquals(List.of(1, 2), readIds(rs));
                }
                Assertions.assertEquals(-1, s.getUpdateCount());

                // Smaller SQL LIMIT wins over maxRows
                s.setMaxRows(3);
                try (ResultSet rs = s.executeQuery("SELECT ID FROM T LIMIT 1")) {
                    Assertions.assertEquals(List.of(1), readIds(rs));
                }

                // Reset maxRows to unlimited
                s.setMaxRows(0);
                try (ResultSet rs = s.executeQuery("SELECT ID FROM T")) {
                    Assertions.assertEquals(List.of(1, 2, 3, 4), readIds(rs));
                }

                Assertions.assertTrue(s.execute("ALTER TABLE T ADD COLUMN EXTRA VARCHAR(10)"));
                Assertions.assertEquals(0, s.getUpdateCount());

                Assertions.assertTrue(s.execute("CREATE TABLE T2 (X INT)"));
                Assertions.assertEquals(0, s.getUpdateCount());
                Assertions.assertTrue(s.execute("DROP TABLE T2"));
                Assertions.assertEquals(0, s.getUpdateCount());

                s.close();
                Assertions.assertThrows(SQLException.class, s::getMaxRows);
                Assertions.assertThrows(SQLException.class, s::getUpdateCount);
                Assertions.assertThrows(SQLException.class, s::getWarnings);
                Assertions.assertThrows(SQLException.class, s::clearWarnings);
            }

            try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                    Statement ss = sc.createStatement()) {
                ss.setMaxRows(2);
                try (ResultSet rs = ss.executeQuery("SELECT ID FROM T")) {
                    Assertions.assertEquals(List.of(1, 2), readIds(rs));
                }
                Assertions.assertEquals(-1, ss.getUpdateCount());
                Assertions.assertNull(ss.getWarnings());
                ss.clearWarnings();
            }
        }
    }

    @Test
    void testPreparedStatementParameterMetaDataAndUpdateCount() throws Exception {
        String url = fileUrl("pmd.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(30))");
            s.execute("INSERT INTO T VALUES (1, 'what?'), (2, 'ok')");

            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT ID FROM T WHERE NAME = '?' /* ? */ AND ID >= ? -- ?\n"
                            + "AND NAME != 'it''s?' AND \"ID\" <= ?")) {
                ParameterMetaData pmd = ps.getParameterMetaData();
                Assertions.assertEquals(2, pmd.getParameterCount());
                Assertions.assertEquals(ParameterMetaData.parameterNullableUnknown, pmd.isNullable(1));
                Assertions.assertFalse(pmd.isSigned(1));
                Assertions.assertEquals(0, pmd.getPrecision(1));
                Assertions.assertEquals(0, pmd.getScale(1));
                Assertions.assertEquals(Types.OTHER, pmd.getParameterType(1));
                Assertions.assertEquals("OTHER", pmd.getParameterTypeName(1));
                Assertions.assertEquals(Object.class.getName(), pmd.getParameterClassName(1));
                Assertions.assertEquals(ParameterMetaData.parameterModeIn, pmd.getParameterMode(1));
                Assertions.assertTrue(pmd.isWrapperFor(SimpleParameterMetaData.class));
                Assertions.assertFalse(pmd.isWrapperFor(String.class));
                Assertions.assertSame(pmd, pmd.unwrap(SimpleParameterMetaData.class));
                Assertions.assertThrows(SQLException.class, () -> pmd.unwrap(String.class));
                Assertions.assertThrows(SQLException.class, () -> pmd.isNullable(0));
                Assertions.assertThrows(SQLException.class, () -> pmd.isNullable(3));
            }

            try (PreparedStatement ps = c.prepareStatement("INSERT INTO T VALUES (?, ?)")) {
                ps.setInt(1, 3);
                ps.setString(2, "third");
                Assertions.assertTrue(ps.execute());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("UPDATE T SET NAME = ? WHERE ID = ?")) {
                ps.setString(1, "upd");
                ps.setInt(2, 3);
                Assertions.assertFalse(ps.execute());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("DELETE FROM T WHERE ID = ?")) {
                ps.setInt(1, 3);
                Assertions.assertFalse(ps.execute());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps =
                    c.prepareStatement("ALTER TABLE T ADD COLUMN NOTE VARCHAR(20)")) {
                Assertions.assertFalse(ps.execute());
                Assertions.assertEquals(0, ps.getUpdateCount());
            }
            try (PreparedStatement ps =
                    c.prepareStatement("ALTER TABLE T ADD COLUMN NOTE2 VARCHAR(20)")) {
                Assertions.assertEquals(0, ps.executeUpdate());
                Assertions.assertEquals(0, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("SELECT ID FROM T WHERE ID >= ?")) {
                ps.setInt(1, 1);
                Assertions.assertTrue(ps.execute());
                Assertions.assertEquals(-1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("INSERT INTO T (ID, NAME) VALUES (?, ?)")) {
                ps.setInt(1, 10);
                ps.setString(2, "ten");
                Assertions.assertEquals(1, ps.executeUpdate());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("UPDATE T SET NAME = ? WHERE ID = ?")) {
                ps.setString(1, "ten2");
                ps.setInt(2, 10);
                Assertions.assertEquals(1, ps.executeUpdate());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("DELETE FROM T WHERE ID = ?")) {
                ps.setInt(1, 10);
                Assertions.assertEquals(1, ps.executeUpdate());
                Assertions.assertEquals(1, ps.getUpdateCount());
            }
            try (PreparedStatement ps = c.prepareStatement("SELECT ID FROM T")) {
                ps.setMaxRows(1);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertEquals(1, readIds(rs).size());
                }
            }
        }

        try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                PreparedStatement sps =
                        sc.prepareStatement("SELECT ID FROM T WHERE ID >= ? AND ID <= ?")) {
            Assertions.assertEquals(2, sps.getParameterMetaData().getParameterCount());
            sps.close();
            Assertions.assertThrows(SQLException.class, sps::getParameterMetaData);
        }
        try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                Statement ss = sc.createStatement()) {
            ss.setMaxRows(1);
            try (ResultSet rs = ss.executeQuery("SELECT ID FROM T LIMIT 2")) {
                Assertions.assertEquals(1, readIds(rs).size());
            }
            ss.setMaxRows(0);
            try (ResultSet rs = ss.executeQuery("SELECT ID FROM T")) {
                Assertions.assertEquals(2, readIds(rs).size());
            }
        }

        Assertions.assertThrows(IllegalArgumentException.class, () -> new SimpleParameterMetaData(-1));
        Assertions.assertEquals(0, SimpleParameterMetaData.countPlaceholders(""));
        Assertions.assertEquals(0, SimpleParameterMetaData.countPlaceholders(null));
        Assertions.assertEquals(0, SimpleParameterMetaData.countPlaceholders("SELECT 'unterminated?"));
        Assertions.assertEquals(0, SimpleParameterMetaData.countPlaceholders("SELECT 1 -- trailing?"));
        Assertions.assertEquals(0, SimpleParameterMetaData.countPlaceholders("SELECT 1 /* unclosed?"));

        // Additional edge-case coverage for XlsDriver & XlsPreparedStatement / XlsResultSet
        Assertions.assertThrows(java.io.IOException.class, () -> XlsDriver.openAllowedStream(null));
        Assertions.assertThrows(java.io.IOException.class, () -> XlsDriver.toSafeFile(null));
        Assertions.assertEquals("0.0.0", XlsDriver.loadDriverVersion(null, "META-INF/no-such.properties"));
        try (Connection c = DriverManager.getConnection(fileUrl("edge_cov.xlsx"));
                Statement s = c.createStatement()) {
            try (PreparedStatement ps = c.prepareStatement("CREATE TABLE ET (ID INT, B BOOLEAN)")) {
                Assertions.assertTrue(ps.execute());
                Assertions.assertEquals(-1, ps.getUpdateCount());
            }
            s.execute("INSERT INTO ET VALUES (1, true)");
            try (ResultSet rs = s.executeQuery("SELECT ID, B FROM ET")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt(1));
                Assertions.assertTrue(rs.getBoolean(2));
            }
            // Exercise XlsResultSet formula edge branches via POI
            XlsConnection xc = (XlsConnection) c;
            org.apache.poi.ss.usermodel.Sheet sh = xc.getWorkBook().getSheet("ET");
            org.apache.poi.ss.usermodel.Row r = sh.createRow(2);
            r.createCell(0).setCellFormula("1/0");
            r.createCell(1).setCellFormula("1/0");
            org.apache.poi.ss.usermodel.Row r2 = sh.createRow(3);
            r2.createCell(0).setCellFormula("IF(TRUE,\"\",\"x\")");
            r2.createCell(1).setCellFormula("1+1");
            org.apache.poi.ss.usermodel.Row r3 = sh.createRow(4);
            r3.createCell(1).setCellFormula("\"text\"");
            try (ResultSet rs = s.executeQuery("SELECT ID, B FROM ET")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertTrue(rs.next());
                Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
                Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(2));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("", rs.getObject(1));
                Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(2));
                Assertions.assertTrue(rs.next());
                Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(2));
            }
        }

        // Verify default Unsupported* interface contracts directly (Java 16+ invokeDefault)
        UnsupportedStatement defStmt = (UnsupportedStatement) java.lang.reflect.Proxy.newProxyInstance(
                UnsupportedStatement.class.getClassLoader(),
                new Class<?>[] {UnsupportedStatement.class},
                java.lang.reflect.InvocationHandler::invokeDefault);
        for (String name : List.of("getMaxRows", "getWarnings", "getUpdateCount", "clearWarnings")) {
            java.lang.reflect.Method m = UnsupportedStatement.class.getMethod(name);
            Assertions.assertThrows(
                    java.sql.SQLFeatureNotSupportedException.class,
                    () -> {
                        try {
                            m.invoke(defStmt);
                        } catch (java.lang.reflect.InvocationTargetException e) {
                            throw e.getCause();
                        }
                    });
        }
        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class, () -> defStmt.setMaxRows(1));
        UnsupportedPreparedStatement defPs = (UnsupportedPreparedStatement) java.lang.reflect.Proxy.newProxyInstance(
                UnsupportedPreparedStatement.class.getClassLoader(),
                new Class<?>[] {UnsupportedPreparedStatement.class},
                java.lang.reflect.InvocationHandler::invokeDefault);
        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class, defPs::getParameterMetaData);
        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class, defPs::getMetaData);
    }
}
