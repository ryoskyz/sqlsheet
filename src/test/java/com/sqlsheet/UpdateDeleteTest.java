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

import com.sqlsheet.parser.SqlSheetParser;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Savepoint;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.UUID;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Unit tests for SQL {@code UPDATE} and {@code DELETE} statements. */
class UpdateDeleteTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static List<String> readRows(Connection conn, String sql) throws SQLException {
        try (Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery(sql)) {
            List<String> out = new ArrayList<>();
            while (rs.next()) {
                out.add(rs.getInt(1) + ":" + rs.getString(2) + ":" + rs.getInt(3));
            }
            return out;
        }
    }

    private static void seed(Connection conn) throws SQLException {
        try (Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE ITEMS (ID DOUBLE, NAME VARCHAR, QTY DOUBLE)");
            stmt.executeUpdate("INSERT INTO ITEMS (ID, NAME, QTY) VALUES (1, 'Alpha', 10)");
            stmt.executeUpdate("INSERT INTO ITEMS (ID, NAME, QTY) VALUES (2, 'Beta', 20)");
            stmt.executeUpdate("INSERT INTO ITEMS (ID, NAME, QTY) VALUES (3, 'Gamma', 30)");
            stmt.executeUpdate("INSERT INTO ITEMS (ID, NAME, QTY) VALUES (4, 'Delta', 40)");
        }
    }

    @Test
    void testUpdateAndDeleteAcrossFormats(@TempDir Path tempDir) throws Exception {
        for (String ext : new String[] {".xlsx", ".xls", ".ods"}) {
            Path file = tempDir.resolve("crud" + ext);
            String scheme = ".ods".equals(ext) ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString();

            try (Connection conn = DriverManager.getConnection(url);
                    Statement stmt = conn.createStatement()) {
                seed(conn);

                // UPDATE with WHERE (literal + multi-column)
                Assertions.assertEquals(
                        2,
                        stmt.executeUpdate(
                                "UPDATE ITEMS SET NAME = 'Updated', QTY = 99 WHERE ID IN (2, 3)"));
                Assertions.assertEquals(
                        List.of("1:Alpha:10", "2:Updated:99", "3:Updated:99", "4:Delta:40"),
                        readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

                // UPDATE with 0 matches
                Assertions.assertEquals(
                        0, stmt.executeUpdate("UPDATE ITEMS SET QTY = 0 WHERE ID = 999"));

                // UPDATE via execute()
                Assertions.assertTrue(
                        stmt.execute("UPDATE ITEMS SET QTY = 15 WHERE ID = 1"));
                // UPDATE without WHERE updates all rows
                Assertions.assertEquals(
                        4, stmt.executeUpdate("UPDATE ITEMS SET QTY = 5"));

                // DELETE middle row shifts trailing rows up
                Assertions.assertEquals(
                        1, stmt.executeUpdate("DELETE FROM ITEMS WHERE ID = 2"));
                Assertions.assertEquals(
                        List.of("1:Alpha:5", "3:Updated:5", "4:Delta:5"),
                        readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

                // DELETE last row (no shift)
                Assertions.assertEquals(
                        1, stmt.executeUpdate("DELETE FROM ITEMS WHERE ID = 4"));
                // DELETE with 0 matches
                Assertions.assertEquals(
                        0, stmt.executeUpdate("DELETE FROM ITEMS WHERE ID = 999"));
                // DELETE via execute()
                Assertions.assertTrue(stmt.execute("DELETE FROM ITEMS WHERE ID = 1"));
                Assertions.assertEquals(
                        List.of("3:Updated:5"),
                        readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

                // DELETE without WHERE removes remaining rows
                Assertions.assertEquals(1, stmt.executeUpdate("DELETE FROM ITEMS"));
                Assertions.assertEquals(
                        List.of(), readRows(conn, "SELECT * FROM ITEMS"));
            }
        }
    }

    @Test
    void testPreparedStatementAndTransactionsAndSavepoint() throws Exception {
        String url = "jdbc:xls:ram:///upd-del-" + UUID.randomUUID() + ".xlsx";
        try (Connection conn = DriverManager.getConnection(url)) {
            conn.setAutoCommit(false);
            seed(conn);
            conn.commit();

            Savepoint sp1 = conn.setSavepoint("before_update");
            try (PreparedStatement ps = conn.prepareStatement(
                    "UPDATE ITEMS SET NAME = ?, QTY = ? WHERE ID = ?")) {
                ps.setString(1, "Renamed");
                ps.setDouble(2, 77.0);
                ps.setDouble(3, 2.0);
                Assertions.assertEquals(1, ps.executeUpdate());

                // execute() on UPDATE returns false
                Assertions.assertFalse(ps.execute());
                // executeQuery() on UPDATE rejected
                Assertions.assertThrows(SQLException.class, ps::executeQuery);
            }
            Assertions.assertEquals(
                    List.of("1:Alpha:10", "2:Renamed:77", "3:Gamma:30", "4:Delta:40"),
                    readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

            try (PreparedStatement ps =
                    conn.prepareStatement("DELETE FROM ITEMS WHERE ID >= ?")) {
                ps.setDouble(1, 3.0);
                Assertions.assertEquals(2, ps.executeUpdate());
                Assertions.assertFalse(ps.execute());
                Assertions.assertThrows(SQLException.class, ps::executeQuery);
            }
            Assertions.assertEquals(
                    List.of("1:Alpha:10", "2:Renamed:77"),
                    readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

            // Roll back to Savepoint restores deleted and updated rows
            conn.rollback(sp1);
            Assertions.assertEquals(
                    List.of("1:Alpha:10", "2:Beta:20", "3:Gamma:30", "4:Delta:40"),
                    readRows(conn, "SELECT * FROM ITEMS ORDER BY ID ASC"));

            // Missing parameter on UPDATE throws SQLException
            try (PreparedStatement ps =
                    conn.prepareStatement("UPDATE ITEMS SET NAME = ? WHERE ID = ?")) {
                Assertions.assertThrows(SQLException.class, ps::executeUpdate);
            }
            conn.commit();
        }
    }

    @Test
    void testRejectionsAndParserErrors(@TempDir Path tempDir) throws Exception {
        // Statement.executeQuery rejects UPDATE / DELETE
        Path xlsx = tempDir.resolve("reject.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            seed(conn);
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeQuery("UPDATE ITEMS SET QTY = 1"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeQuery("DELETE FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("UPDATE ITEMS SET UNKNOWN_COL = 1"));
        }

        // Read-only connection rejects UPDATE / DELETE with SQLState 25006
        try (Connection ro = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
                Statement stmt = ro.createStatement()) {
            SQLException updEx = Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("UPDATE TEST SET A = 1"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, updEx.getSQLState());
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("DELETE FROM TEST"));
        }

        // readStreaming=true rejects UPDATE / DELETE (SQLState 25006)
        try (Connection rs = DriverManager.getConnection(url + "?readStreaming=true");
                Statement stmt = rs.createStatement()) {
            SQLException rsUpd = Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("UPDATE ITEMS SET QTY = 1"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, rsUpd.getSQLState());
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("DELETE FROM ITEMS"));
        }

        // writeStreaming=true rejects UPDATE / DELETE (SQLState 22023)
        Path wsFile = tempDir.resolve("ws.xlsx");
        try (Connection ws = DriverManager.getConnection(
                "jdbc:xls:" + wsFile.toUri().toASCIIString() + "?writeStreaming=true");
                Statement stmt = ws.createStatement()) {
            SQLException wsUpd = Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("UPDATE ITEMS SET QTY = 1"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, wsUpd.getSQLState());
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("DELETE FROM ITEMS"));
        }

        // Parser errors for unsupported UPDATE / DELETE forms
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("UPDATE T SET A = 1 FROM U"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("UPDATE T SET (A, B) = (1)"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("DELETE T FROM T INNER JOIN U ON T.ID = U.ID"));
    }
}
