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
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code SELECT ... INTO <new_table>}.
 */
class SelectIntoTest {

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

    @Test
    void testSelectIntoAcrossFormatsWithFiltersAndAliases() throws SQLException {
        for (String name : List.of("sinto.xls", "sinto.xlsx", "sinto.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE SRC (ID INT, GRP VARCHAR(10), AMT DOUBLE)");
                s.execute("INSERT INTO SRC VALUES (1, 'A', 10.5)");
                s.execute("INSERT INTO SRC VALUES (2, 'B', 20.0)");
                s.execute("INSERT INTO SRC VALUES (3, 'A', 30.0)");

                int count = s.executeUpdate(
                        "SELECT ID, AMT * 2 AS DOUBLED INTO COPY_A FROM SRC "
                                + "WHERE GRP = 'A' ORDER BY ID DESC");
                Assertions.assertEquals(2, count);
                Assertions.assertEquals(2, s.getUpdateCount());

                try (ResultSet rs = s.executeQuery("SELECT ID, DOUBLED FROM COPY_A")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(3, rs.getInt(1));
                    Assertions.assertEquals(60.0, rs.getDouble(2), 1e-9);
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(1, rs.getInt(1));
                    Assertions.assertEquals(21.0, rs.getDouble(2), 1e-9);
                    Assertions.assertFalse(rs.next());
                }

                // Via execute() with SELECT *
                Assertions.assertTrue(s.execute("SELECT * INTO COPY_ALL FROM SRC LIMIT 1"));
                Assertions.assertEquals(1, s.getUpdateCount());

                // Aggregate query into sheet
                Assertions.assertEquals(
                        1,
                        s.executeUpdate("SELECT COUNT(*) AS CNT, SUM(AMT) AS TOTAL INTO SUMMARY FROM SRC"));
                try (ResultSet rs = s.executeQuery("SELECT CNT, TOTAL FROM SUMMARY")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(3L, rs.getLong(1));
                    Assertions.assertEquals(60.5, rs.getDouble(2), 1e-9);
                }

                // Collision rejected (case-insensitive)
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("SELECT * INTO copy_a FROM SRC"));
                // executeQuery rejected for SELECT INTO
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeQuery("SELECT * INTO SHOULD_FAIL FROM SRC"));
            }

            // Persists across reopen
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM COPY_A")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2L, rs.getLong(1));
            }
        }
    }

    @Test
    void testSelectIntoRollbackReadOnlyStreamingAndParserErrors() throws SQLException {
        String url = fileUrl("sinto_err.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE SRC (ID INT)");
            s.execute("INSERT INTO SRC VALUES (1)");
        }
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setAutoCommit(false);
            Assertions.assertEquals(1, s.executeUpdate("SELECT * INTO TMP FROM SRC"));
            c.rollback();
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT * FROM TMP"));
        }

        // Read-only connection rejected with SQLSTATE 25006
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setReadOnly(true);
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("SELECT * INTO RO_T FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // readStreaming rejected with SQLSTATE 25006
        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT * INTO RS_T FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // writeStreaming rejected with SQLSTATE 22023
        String wsUrl = fileUrl("sinto_ws.xlsx") + "?writeStreaming=true";
        try (Connection c = DriverManager.getConnection(wsUrl);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE SRC (ID INT)");
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("SELECT * INTO WS_T FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, ex.getSQLState());
        }

        // Parser rejects empty target table name
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * INTO \"   \" FROM SRC"));
    }
}
