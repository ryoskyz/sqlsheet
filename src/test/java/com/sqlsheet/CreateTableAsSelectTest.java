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
import java.sql.SQLException;
import java.sql.Statement;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code CREATE TABLE [IF NOT EXISTS] <new_table> AS SELECT ...}. */
class CreateTableAsSelectTest {

    @TempDir
    Path tempDir;

    private Path seedWorkbook(String name) throws Exception {
        Path file = tempDir.resolve(name);
        String url = "jdbc:xls:" + file.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE SRC(ID INT, NAME VARCHAR(32), SCORE DOUBLE)");
            s.executeUpdate(
                    "INSERT INTO SRC(ID, NAME, SCORE) VALUES"
                            + " (1, 'Alice', 90.5),"
                            + " (2, 'Bob', 75.0),"
                            + " (3, 'Carol', 95.0)");
        }
        return file;
    }

    @Test
    void testCreateTableAsSelectAndIfNotExists() throws Exception {
        Path file = seedWorkbook("ctas.xlsx");
        String url = "jdbc:xls:" + file.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            int inserted = s.executeUpdate(
                    "CREATE TABLE TOP AS SELECT ID, NAME, SCORE FROM SRC WHERE SCORE >= 90 ORDER BY ID");
            Assertions.assertEquals(2, inserted);
            Assertions.assertEquals(2, s.getUpdateCount());

            try (ResultSet rs = s.executeQuery("SELECT * FROM TOP ORDER BY ID")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt("ID"));
                Assertions.assertEquals("Alice", rs.getString("NAME"));
                Assertions.assertEquals(90.5, rs.getDouble("SCORE"), 1e-9);
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3, rs.getInt("ID"));
                Assertions.assertEquals("Carol", rs.getString("NAME"));
                Assertions.assertFalse(rs.next());
            }

            // Collision without IF NOT EXISTS throws
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("CREATE TABLE top AS SELECT * FROM SRC"));

            // IF NOT EXISTS is a no-op returning 0
            Assertions.assertEquals(
                    0,
                    s.executeUpdate("CREATE TABLE IF NOT EXISTS TOP AS SELECT * FROM SRC"));

            // execute() path also works
            Assertions.assertTrue(
                    s.execute("CREATE TABLE ALL_COPY AS SELECT ID, NAME FROM SRC"));
            Assertions.assertEquals(3, s.getUpdateCount());

            // executeQuery() rejects CTAS
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("CREATE TABLE Q_COPY AS SELECT * FROM SRC"));

            // Non-PlainSelect CTAS rejected
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate(
                            "CREATE TABLE U_COPY AS SELECT ID FROM SRC UNION SELECT ID FROM SRC"));

            // Empty-column CREATE TABLE without select source still works
            s.executeUpdate("CREATE TABLE IF NOT EXISTS PLAIN(A INT, B VARCHAR(16))");
            s.executeUpdate("CREATE TABLE IF NOT EXISTS PLAIN(A INT, B VARCHAR(16))");

            // Default CreateTableStatement.getSelectSource() returns null
            com.sqlsheet.parser.CreateTableStatement def =
                    new com.sqlsheet.parser.CreateTableStatement() {
                        @Override
                        public String getTable() {
                            return "T";
                        }

                        @Override
                        public java.util.List<String> getColumns() {
                            return java.util.List.of("A");
                        }

                        @Override
                        public java.util.List<String> getTypes() {
                            return java.util.List.of("INT");
                        }
                    };
            Assertions.assertNull(def.getSelectSource());
        }
    }

    @Test
    void testCreateTableAsSelectModeRejections() throws Exception {
        Path file = seedWorkbook("ctas_modes.xlsx");
        String baseUrl = "jdbc:xls:" + file.toUri().toASCIIString();

        try (Connection c = DriverManager.getConnection(baseUrl + "?readStreaming=true");
                Statement s = c.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("CREATE TABLE T AS SELECT * FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        Path wsFile = tempDir.resolve("ctas_ws.xlsx");
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:" + wsFile.toUri().toASCIIString() + "?writeStreaming=true");
                Statement s = c.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("CREATE TABLE T AS SELECT 1 AS A"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, ex.getSQLState());
        }
    }
}
