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
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code ALTER TABLE ADD COLUMN}, {@code Connection.setReadOnly(true)}, and non-streaming
 * {@link PreparedStatement#getMetaData()}.
 */
class AlterTableAndJdbcCompatTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.toLowerCase(java.util.Locale.ROOT).endsWith(".ods")
                ? "jdbc:ods:" + path
                : "jdbc:xls:" + path;
    }

    @Test
    void testAlterTableAddColumnAcrossWritableFormats() throws SQLException {
        for (String name : List.of("alt.xls", "alt.xlsx", "alt.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(30))");
                s.execute("INSERT INTO T (ID, NAME) VALUES (1, 'Alice')");

                // Verify cached result set invalidation when adding a column
                try (ResultSet before = s.executeQuery("SELECT * FROM T")) {
                    Assertions.assertEquals(2, before.getMetaData().getColumnCount());
                }
                Assertions.assertEquals(
                        0, s.executeUpdate("ALTER TABLE T ADD COLUMN EMAIL VARCHAR(100)"));
                Assertions.assertTrue(s.execute("ALTER TABLE T ADD AGE INT"));
                s.executeUpdate("UPDATE T SET EMAIL = 'a@example.com', AGE = 30 WHERE ID = 1");

                // PreparedStatement ALTER TABLE
                try (PreparedStatement ps =
                        c.prepareStatement("ALTER TABLE T ADD COLUMN NOTE VARCHAR(50)")) {
                    Assertions.assertNull(ps.getMetaData());
                    Assertions.assertEquals(0, ps.executeUpdate());
                    Assertions.assertFalse(ps.execute());
                } catch (SQLException duplicateOnSecond) {
                    // execute() runs the same ALTER again after executeUpdate()
                    Assertions.assertTrue(duplicateOnSecond.getMessage().contains("already exists"));
                }

                // Multi-column ADD, IF EXISTS on existing table, and IF EXISTS on missing table
                s.executeUpdate("ALTER TABLE T ADD (DEPT VARCHAR(20), FLAG BOOLEAN)");
                s.executeUpdate("ALTER TABLE IF EXISTS T ADD COLUMN TAG VARCHAR(20)");
                s.executeUpdate("ALTER TABLE IF EXISTS MISSING_TBL ADD COLUMN X INT");

                try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                    ResultSetMetaData md = rs.getMetaData();
                    Assertions.assertEquals(8, md.getColumnCount());
                    Assertions.assertEquals("EMAIL", md.getColumnName(3));
                    Assertions.assertEquals("AGE", md.getColumnName(4));
                    Assertions.assertEquals("NOTE", md.getColumnName(5));
                    Assertions.assertEquals("DEPT", md.getColumnName(6));
                    Assertions.assertEquals("FLAG", md.getColumnName(7));
                    Assertions.assertEquals("TAG", md.getColumnName(8));
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals("a@example.com", rs.getString(3));
                    Assertions.assertEquals(30, rs.getInt(4));
                }
            }

            // Re-open and verify persistence
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(8, rs.getMetaData().getColumnCount());
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("Alice", rs.getString("NAME"));
                Assertions.assertEquals("a@example.com", rs.getString("EMAIL"));
            }
        }
    }

    @Test
    void testAlterTableValidationAndRollback() throws SQLException {
        String url = fileUrl("alt_tx.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(30))");
            s.execute("INSERT INTO T (ID, NAME) VALUES (1, 'Alice')");

            // Duplicate column (case-insensitive)
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("ALTER TABLE T ADD COLUMN id INT"));
            // Duplicate within same multi-column ADD
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("ALTER TABLE T ADD (Z INT, z VARCHAR(10))"));
            // Unsupported operations
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("ALTER TABLE T DROP PRIMARY KEY"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("ALTER TABLE T ADD COLUMN BAD INT"));
            try (PreparedStatement ps =
                    c.prepareStatement("ALTER TABLE T ADD COLUMN BAD2 INT")) {
                Assertions.assertThrows(SQLException.class, ps::executeQuery);
            }
            // Missing table without IF EXISTS
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("ALTER TABLE NO_SUCH ADD COLUMN X INT"));
            // PreparedStatement execute() success branch
            try (PreparedStatement ps =
                    c.prepareStatement("ALTER TABLE T ADD COLUMN TEMP_COL INT")) {
                Assertions.assertFalse(ps.execute());
            }

            // Transaction rollback removes added column
            c.setAutoCommit(false);
            s.executeUpdate("ALTER TABLE T ADD COLUMN ROLLED_BACK VARCHAR(20)");
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(4, rs.getMetaData().getColumnCount());
            }
            c.rollback();
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(3, rs.getMetaData().getColumnCount());
            }
        }

        // Disallowed on writeStreaming connections (SQLState 22023)
        String streamOdsUrl = fileUrl("alt_stream.ods") + "?writeStreaming=true";
        try (Connection c = DriverManager.getConnection(streamOdsUrl);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT)");
            SQLException altEx = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("ALTER TABLE T ADD COLUMN X INT"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, altEx.getSQLState());
            try (PreparedStatement ps = c.prepareStatement("SELECT * FROM T")) {
                SQLException mdEx = Assertions.assertThrows(SQLException.class, ps::getMetaData);
                Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, mdEx.getSQLState());
            }
        }

        // Unsupported on inherently read-only connection (classpath)
        try (Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xls")) {
            Assertions.assertTrue(c.isReadOnly());
            Assertions.assertThrows(SQLException.class, () -> c.setReadOnly(false));
        }

        // Missing header row with custom headLine
        try (Connection c = DriverManager.getConnection(url + "?headLine=5");
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("ALTER TABLE T ADD COLUMN BAD INT"));
        }
    }

    @Test
    void testSetReadOnlyEnforcedOnWritableConnection() throws SQLException {
        String url = fileUrl("ro_guard.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(30))");
            s.execute("INSERT INTO T (ID, NAME) VALUES (1, 'Alice')");
            Assertions.assertFalse(c.isReadOnly());

            c.setReadOnly(true);
            Assertions.assertTrue(c.isReadOnly());

            SQLException roCreate = Assertions.assertThrows(
                    SQLException.class, () -> s.execute("CREATE TABLE T2 (ID INT)"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, roCreate.getSQLState());
            Assertions.assertThrows(
                    SQLException.class, () -> s.execute("DROP TABLE T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("ALTER TABLE T ADD COLUMN X INT"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("INSERT INTO T (ID, NAME) VALUES (2, 'Bob')"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("UPDATE T SET NAME = 'Eve' WHERE ID = 1"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("DELETE FROM T WHERE ID = 1"));
            SQLException acEx = Assertions.assertThrows(
                    SQLException.class, () -> c.setAutoCommit(false));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, acEx.getSQLState());

            // Exclusive streaming flags and writeStreaming on read-only targets throw SQLException
            SQLException bothEx = Assertions.assertThrows(
                    SQLException.class,
                    () -> DriverManager.getConnection(
                            url + "?readStreaming=true&writeStreaming=true"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, bothEx.getSQLState());
            SQLException roStreamEx = Assertions.assertThrows(
                    SQLException.class,
                    () -> DriverManager.getConnection(
                            "jdbc:xls:classpath:/test.xlsx?writeStreaming=true"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, roStreamEx.getSQLState());

            // SELECT still works while read-only
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("Alice", rs.getString("NAME"));
            }

            // Can disable user read-only mode back to writable
            c.setReadOnly(false);
            Assertions.assertFalse(c.isReadOnly());
            Assertions.assertEquals(
                    1, s.executeUpdate("INSERT INTO T (ID, NAME) VALUES (2, 'Bob')"));

            // Cannot enable read-only mode with uncommitted writes
            c.setAutoCommit(false);
            s.executeUpdate("INSERT INTO T (ID, NAME) VALUES (3, 'Carol')");
            Assertions.assertThrows(SQLException.class, () -> c.setReadOnly(true));
            c.commit();
            c.setReadOnly(true);
            Assertions.assertTrue(c.isReadOnly());
        }
    }

    @Test
    void testPreparedStatementGetMetaDataNonStreaming() throws SQLException {
        for (String name : List.of("psmd.xls", "psmd.xlsx", "psmd.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(30), SCORE DOUBLE)");
                s.execute("INSERT INTO T (ID, NAME, SCORE) VALUES (1, 'Alice', 95.5)");
            }

            try (Connection c = DriverManager.getConnection(url)) {
                // SELECT * before executeQuery
                try (PreparedStatement ps =
                        c.prepareStatement("SELECT * FROM T WHERE ID = ?")) {
                    ResultSetMetaData md = ps.getMetaData();
                    Assertions.assertNotNull(md);
                    Assertions.assertEquals(3, md.getColumnCount());
                    Assertions.assertEquals("ID", md.getColumnName(1));
                    Assertions.assertEquals("NAME", md.getColumnName(2));
                    Assertions.assertEquals("SCORE", md.getColumnName(3));
                }

                // Projected SELECT with AS alias before executeQuery
                try (PreparedStatement ps =
                        c.prepareStatement("SELECT NAME AS STUDENT, SCORE FROM T")) {
                    ResultSetMetaData md = ps.getMetaData();
                    Assertions.assertNotNull(md);
                    Assertions.assertEquals(2, md.getColumnCount());
                    Assertions.assertEquals("STUDENT", md.getColumnLabel(1));
                    Assertions.assertEquals("NAME", md.getColumnName(1));
                    Assertions.assertEquals("SCORE", md.getColumnLabel(2));
                }

                // After execute() keeps resultSet open
                try (PreparedStatement ps = c.prepareStatement("SELECT ID FROM T")) {
                    Assertions.assertTrue(ps.execute());
                    ResultSetMetaData md = ps.getMetaData();
                    Assertions.assertNotNull(md);
                    Assertions.assertEquals(1, md.getColumnCount());
                    Assertions.assertEquals("ID", md.getColumnName(1));
                }

                // Non-SELECT statements return null per JDBC spec
                for (String nonSelect : List.of(
                        "INSERT INTO T (ID, NAME, SCORE) VALUES (?, ?, ?)",
                        "UPDATE T SET SCORE = ? WHERE ID = ?",
                        "DELETE FROM T WHERE ID = ?",
                        "CREATE TABLE T2 (A INT)",
                        "DROP TABLE T2",
                        "ALTER TABLE T ADD COLUMN EXTRA VARCHAR(10)")) {
                    try (PreparedStatement ps = c.prepareStatement(nonSelect)) {
                        Assertions.assertNull(ps.getMetaData());
                    }
                }

                // Fresh PreparedStatement reflects ALTER TABLE
                try (Statement s = c.createStatement()) {
                    s.executeUpdate("ALTER TABLE T ADD COLUMN GRADE VARCHAR(5)");
                }
                try (PreparedStatement ps = c.prepareStatement("SELECT * FROM T")) {
                    Assertions.assertEquals(4, ps.getMetaData().getColumnCount());
                    Assertions.assertEquals("GRADE", ps.getMetaData().getColumnName(4));
                    ps.close();
                    Assertions.assertThrows(SQLException.class, ps::getMetaData);
                }
            }
        }
    }

    @Test
    void testAlterTableMultiAndHeaderlessValidation() throws SQLException {
        String url = fileUrl("alt_multi.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT)");
            s.executeUpdate("ALTER TABLE T ADD (A INT, B VARCHAR(10))");
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT * FROM T WHERE NO_COL = 1"));
            // Switching readOnly=true in manual transaction with no pending writes succeeds
            c.setAutoCommit(false);
            c.commit();
            c.setReadOnly(true);
            Assertions.assertTrue(c.isReadOnly());
            c.setReadOnly(false);
            c.rollback();
            // After closing resultSet, ps.getMetaData() still resolves from table schema
            try (PreparedStatement ps = c.prepareStatement("SELECT * FROM T")) {
                Assertions.assertTrue(ps.execute());
                ps.getResultSet().close();
                Assertions.assertEquals(3, ps.getMetaData().getColumnCount());
            }
        }
    }
}
