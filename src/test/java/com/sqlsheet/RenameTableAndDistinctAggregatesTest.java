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

import com.sqlsheet.parser.AlterTableStatement;
import com.sqlsheet.parser.SqlSheetParser;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.util.Collections;
import java.util.List;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code ALTER TABLE ... RENAME TO} and {@code SUM/AVG/MIN/MAX(DISTINCT ...)}.
 */
class RenameTableAndDistinctAggregatesTest {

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
    void testRenameTableAcrossFormats() throws SQLException {
        for (String name : List.of("ren.xls", "ren.xlsx", "ren.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE SRC (ID INT, VAL DOUBLE)");
                s.execute("CREATE TABLE OTHER (ID INT)");
                s.execute("INSERT INTO SRC VALUES (1, 10.0)");
                // Warm sheet2rs cache
                try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM SRC")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(1L, rs.getLong(1));
                }

                // Collision rejected (case-insensitive)
                Assertions.assertThrows(
                        SQLException.class, () -> s.execute("ALTER TABLE SRC RENAME TO other"));
                // Missing table rejected without IF EXISTS
                Assertions.assertThrows(
                        SQLException.class, () -> s.execute("ALTER TABLE NOPE RENAME TO X"));
                // IF EXISTS missing table is no-op
                s.execute("ALTER TABLE IF EXISTS NOPE RENAME TO X");

                // Case-only rename allowed
                s.execute("ALTER TABLE SRC RENAME TO src");
                // Actual rename
                s.execute("ALTER TABLE src RENAME TO DEST");
                Assertions.assertThrows(
                        SQLException.class, () -> s.executeQuery("SELECT * FROM SRC"));
                try (ResultSet rs = s.executeQuery("SELECT ID, VAL FROM DEST")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(1, rs.getInt(1));
                    Assertions.assertEquals(10.0, rs.getDouble(2), 1e-9);
                }
            }

            // Persists across reopen
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM DEST")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1L, rs.getLong(1));
            }
        }
    }

    @Test
    void testRenameTableRollbackReadOnlyEmptyAndErrors() throws Exception {
        String url = fileUrl("ren_tx.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T1 (ID INT)");
            s.execute("INSERT INTO T1 VALUES (42)");
            c.setAutoCommit(false);
            s.execute("ALTER TABLE T1 RENAME TO T2");
            try (ResultSet rs = s.executeQuery("SELECT ID FROM T2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(42, rs.getInt(1));
            }
            c.rollback();
            try (ResultSet rs = s.executeQuery("SELECT ID FROM T1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(42, rs.getInt(1));
            }
            c.setAutoCommit(true);
            // Invalid sheet name character rejected by POI and wrapped in SQLException
            Assertions.assertThrows(
                    SQLException.class, () -> s.execute("ALTER TABLE T1 RENAME TO \"BAD:NAME\""));
        }

        // Read-only connection rejected with SQLSTATE 25006
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setReadOnly(true);
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> s.execute("ALTER TABLE T1 RENAME TO T3"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // Empty sheet without header row can still be renamed
        Path emptyPath = tempDir.resolve("empty_sheet.xlsx");
        try (Workbook wb = new XSSFWorkbook();
                FileOutputStream fos = new FileOutputStream(emptyPath.toFile())) {
            wb.createSheet("BLANK_SHEET");
            wb.write(fos);
        }
        String emptyUrl = "jdbc:xls:" + emptyPath.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(emptyUrl);
                Statement s = c.createStatement()) {
            s.execute("ALTER TABLE BLANK_SHEET RENAME TO RENAMED_BLANK");
        }

        // Default AlterTableStatement.getNewTable() returns null
        AlterTableStatement dummy = new AlterTableStatement() {
            @Override
            public String getTable() {
                return "T";
            }

            @Override
            public List<String> getColumns() {
                return Collections.emptyList();
            }

            @Override
            public List<String> getTypes() {
                return Collections.emptyList();
            }

            @Override
            public boolean isIfExists() {
                return false;
            }
        };
        Assertions.assertNull(dummy.getNewTable());

        // Blank/quote-only new table name rejected by parser and getters verified
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("ALTER TABLE T RENAME TO \"   \""));
        AlterTableStatement parsed =
                (AlterTableStatement) parser.parse("ALTER TABLE T RENAME TO U");
        Assertions.assertEquals(List.of(), parsed.getColumns());
        Assertions.assertEquals(List.of(), parsed.getTypes());
        Assertions.assertEquals("U", parsed.getNewTable());
        Assertions.assertEquals(AlterTableStatement.Operation.RENAME_TABLE, parsed.getOperation());
    }

    @Test
    void testDistinctAggregatesAndStreamingRejection() throws SQLException {
        String url = fileUrl("dagg.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE N (GRP VARCHAR(10), AMT DOUBLE)");
            s.execute("INSERT INTO N VALUES ('A', 10.0)");
            s.execute("INSERT INTO N VALUES ('A', 10.0)");
            s.execute("INSERT INTO N VALUES ('A', 20.0)");
            s.execute("INSERT INTO N VALUES ('A', NULL)");
            s.execute("INSERT INTO N VALUES ('B', 30.0)");

            try (ResultSet rs = s.executeQuery(
                    "SELECT SUM(DISTINCT AMT), AVG(DISTINCT AMT), "
                            + "MIN(DISTINCT AMT), MAX(DISTINCT AMT) FROM N WHERE GRP = 'A'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(30.0, rs.getDouble(1), 1e-9);
                Assertions.assertEquals(15.0, rs.getDouble(2), 1e-9);
                Assertions.assertEquals(10.0, rs.getDouble(3), 1e-9);
                Assertions.assertEquals(20.0, rs.getDouble(4), 1e-9);
            }

            try (ResultSet rs = s.executeQuery(
                    "SELECT SUM(DISTINCT AMT), AVG(DISTINCT AMT) FROM N WHERE GRP = 'Z'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject(1));
                Assertions.assertNull(rs.getObject(2));
            }
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT SUM(DISTINCT GRP) FROM N"));
        }

        // Streaming rejects DISTINCT aggregates
        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT SUM(DISTINCT AMT) FROM N"));
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT AVG(DISTINCT AMT) FROM N"));
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT MIN(DISTINCT AMT) FROM N"));
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT MAX(DISTINCT AMT) FROM N"));
        }
    }
}
