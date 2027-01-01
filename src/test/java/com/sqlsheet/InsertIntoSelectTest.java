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

import com.sqlsheet.parser.InsertIntoStatement;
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
 * Tests for {@code INSERT INTO 
 * 
<table>
 *  [(cols)] SELECT ...}.
 */
class InsertIntoSelectTest {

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
    void testInsertIntoSelectAcrossFormatsAndSelfInsert() throws SQLException {
        for (String name : List.of("insel.xls", "insel.xlsx", "insel.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE SRC (ID INT, NAME VARCHAR(20))");
                s.execute("CREATE TABLE DEST (NAME VARCHAR(20), ID INT)");
                s.execute("INSERT INTO SRC VALUES (1, 'a')");
                s.execute("INSERT INTO SRC VALUES (2, 'b')");

                // Explicit column list with reordered columns
                int n1 = s.executeUpdate(
                        "INSERT INTO DEST (ID, NAME) SELECT ID, NAME FROM SRC WHERE ID = 1");
                Assertions.assertEquals(1, n1);
                Assertions.assertEquals(1, s.getUpdateCount());

                // Self-referential INSERT must snapshot rows and not loop forever
                int n2 = s.executeUpdate("INSERT INTO SRC SELECT * FROM SRC");
                Assertions.assertEquals(2, n2);
                try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM SRC")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(4L, rs.getLong(1));
                }

                // Via execute()
                Assertions.assertTrue(
                        s.execute("INSERT INTO DEST (NAME, ID) SELECT DISTINCT NAME, ID FROM SRC"));
                Assertions.assertEquals(2, s.getUpdateCount());

                // Column count mismatch rejected
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("INSERT INTO DEST SELECT ID FROM SRC"));
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("INSERT INTO DEST (ID, NAME) SELECT ID FROM SRC"));
                // executeQuery rejected for INSERT ... SELECT
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeQuery("INSERT INTO DEST (ID, NAME) SELECT ID, NAME FROM SRC"));
            }

            // Persists across reopen
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM DEST")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3L, rs.getLong(1));
            }
        }
    }

    @Test
    void testInsertIntoSelectRollbackReadOnlyAndStreamingErrors() throws SQLException {
        String url = fileUrl("insel_err.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE SRC (ID INT)");
            s.execute("CREATE TABLE DEST (ID INT)");
            s.execute("INSERT INTO SRC VALUES (10)");
        }
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setAutoCommit(false);
            Assertions.assertEquals(1, s.executeUpdate("INSERT INTO DEST SELECT * FROM SRC"));
            c.rollback();
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM DEST")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(0L, rs.getLong(1));
            }
        }

        // Read-only connection rejected
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setReadOnly(true);
            SQLException ex = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("INSERT INTO DEST SELECT * FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // readStreaming rejected
        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("INSERT INTO DEST SELECT * FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // writeStreaming rejected
        String wsUrl = fileUrl("insel_ws.xlsx") + "?writeStreaming=true";
        try (Connection c = DriverManager.getConnection(wsUrl);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE SRC (ID INT)");
            SQLException ex = Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("INSERT INTO SRC SELECT * FROM SRC"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, ex.getSQLState());
        }

        // Default getSelectSource() and parsed getters
        InsertIntoStatement parsed =
                (InsertIntoStatement) new SqlSheetParser().parse("INSERT INTO DEST (ID) SELECT ID FROM SRC");
        Assertions.assertNotNull(parsed.getSelectSource());
        Assertions.assertTrue(parsed.getValues().isEmpty());
        Assertions.assertTrue(parsed.getValueRows().isEmpty());
        Assertions.assertEquals(List.of("ID"), parsed.getColumns());
    }
}
