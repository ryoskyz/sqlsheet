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
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Statement;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code TRUNCATE TABLE}, {@code ALTER TABLE DROP COLUMN}, and {@code ALTER TABLE RENAME COLUMN}. */
class TruncateAndAlterColumnsTest {

    @TempDir
    Path tempDir;

    private Path createWorkbook(String name) throws Exception {
        Path file = tempDir.resolve(name);
        String scheme = name.endsWith(".ods") ? "jdbc:ods:" : "jdbc:xls:";
        try (Connection c = DriverManager.getConnection(scheme + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, NAME VARCHAR(32), FLAG BOOLEAN, NOTE VARCHAR(32))");
            s.executeUpdate(
                    "INSERT INTO T(ID, NAME, FLAG, NOTE) VALUES"
                            + " (1, 'Alice', TRUE, 'n1'),"
                            + " (2, 'Bob', FALSE, NULL)");
        }
        return file;
    }

    @Test
    void testDropAndRenameColumnAcrossFormats() throws Exception {
        for (String name : new String[] {"cols.xlsx", "cols.xls", "cols.ods"}) {
            Path file = createWorkbook(name);
            String scheme = name.endsWith(".ods") ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString();
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                // Rename column
                Assertions.assertEquals(
                        0, s.executeUpdate("ALTER TABLE T RENAME COLUMN NAME TO FULL_NAME"));
                // Case-only rename on same column allowed
                s.execute("ALTER TABLE T RENAME COLUMN full_name TO FULL_NAME");
                // Drop middle column (shifts FLAG and NOTE left)
                s.executeUpdate("ALTER TABLE T DROP COLUMN FULL_NAME");
                // DROP COLUMN IF EXISTS on missing column is no-op
                s.executeUpdate("ALTER TABLE T DROP COLUMN IF EXISTS MISSING_COL");

                try (ResultSet rs = s.executeQuery("SELECT * FROM T ORDER BY ID ASC")) {
                    ResultSetMetaData md = rs.getMetaData();
                    Assertions.assertEquals(3, md.getColumnCount());
                    Assertions.assertEquals("ID", md.getColumnName(1));
                    Assertions.assertEquals("FLAG", md.getColumnName(2));
                    Assertions.assertEquals("NOTE", md.getColumnName(3));

                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(1, rs.getInt(1));
                    Assertions.assertTrue(rs.getBoolean(2));
                    Assertions.assertEquals("n1", rs.getString(3));

                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2, rs.getInt(1));
                    Assertions.assertFalse(rs.getBoolean(2));
                    Assertions.assertNull(rs.getObject(3));
                    Assertions.assertFalse(rs.next());
                }

                // Error cases
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("ALTER TABLE T DROP COLUMN NO_SUCH"));
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("ALTER TABLE T RENAME COLUMN NO_SUCH TO X"));
                Assertions.assertThrows(
                        SQLException.class,
                        () -> s.executeUpdate("ALTER TABLE T RENAME COLUMN FLAG TO NOTE"));
            }
        }
    }

    @Test
    void testTruncatePreparedAndRollback() throws Exception {
        Path xlsx = createWorkbook("trunc.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            c.setAutoCommit(false);
            s.executeUpdate("TRUNCATE TABLE T");
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(0L, rs.getLong(1));
            }
            c.rollback();
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2L, rs.getLong(1));
            }

            // PreparedStatement TRUNCATE execute() / executeUpdate() / executeQuery() rejection
            try (PreparedStatement ps = c.prepareStatement("TRUNCATE TABLE T")) {
                Assertions.assertThrows(SQLException.class, ps::executeQuery);
                Assertions.assertFalse(ps.execute());
                Assertions.assertEquals(0, ps.executeUpdate());
            }
            c.commit();

            // Statement.execute() TRUNCATE branch
            s.execute("TRUNCATE TABLE T");
            // Header remains intact after commit
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(4, rs.getMetaData().getColumnCount());
                Assertions.assertFalse(rs.next());
            }
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("TRUNCATE TABLE T"));
        }

        // Shifting numeric, formula, error, blank, and sparse null cells on DROP COLUMN
        Path sparse = tempDir.resolve("sparse_drop.xlsx");
        try (org.apache.poi.xssf.usermodel.XSSFWorkbook wb =
                new org.apache.poi.xssf.usermodel.XSSFWorkbook()) {
            org.apache.poi.ss.usermodel.Sheet sh = wb.createSheet("S");
            org.apache.poi.ss.usermodel.Row h = sh.createRow(0);
            h.createCell(0).setCellValue("DROPME");
            h.createCell(1).setCellValue("NUM");
            h.createCell(2).setCellValue("FRM");
            h.createCell(3).setCellValue("ERR");
            h.createCell(4).setCellValue("BLK");
            h.createCell(5).setCellValue("GAP");
            org.apache.poi.ss.usermodel.Row r1 = sh.createRow(1);
            r1.createCell(0).setCellValue("x");
            r1.createCell(1).setCellValue(42.0);
            r1.createCell(2).setCellFormula("1+1");
            r1.createCell(3).setCellValue("ok");
            r1.createCell(4).setBlank();
            // cell 5 intentionally null after non-null cell 4 to exercise null shift
            org.apache.poi.ss.usermodel.Row r2 = sh.createRow(2);
            r2.createCell(0).setCellValue("y");
            r2.createCell(2).setCellValue("after_gap"); // cell 1 null -> triggers src == null
            r2.createCell(3).setCellErrorValue(
                    org.apache.poi.ss.usermodel.FormulaError.DIV0.getCode());
            try (java.io.OutputStream os = java.nio.file.Files.newOutputStream(sparse)) {
                wb.write(os);
            }
        }
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + sparse.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("ALTER TABLE S DROP COLUMN DROPME");
            // Drop ERR column too before SELECT (ResultSetMetaData rejects ERROR cells)
            s.executeUpdate("ALTER TABLE S DROP COLUMN ERR");
            try (ResultSet rs = s.executeQuery("SELECT NUM, FRM FROM S")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(42.0, rs.getDouble("NUM"), 1e-9);
                Assertions.assertEquals(2.0, rs.getDouble("FRM"), 1e-9);
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject("NUM"));
                Assertions.assertEquals("after_gap", rs.getString("FRM"));
            }
        }

        // Parser metadata assertions for DROP / RENAME
        com.sqlsheet.parser.SqlSheetParser parser = new com.sqlsheet.parser.SqlSheetParser();
        AlterTableStatement dropStmt =
                (AlterTableStatement) parser.parse("ALTER TABLE T DROP COLUMN IF EXISTS B");
        Assertions.assertTrue(dropStmt.getTypes().isEmpty());
        Assertions.assertFalse(dropStmt.isIfExists());
        Assertions.assertTrue(dropStmt.isColumnIfExists());
        AlterTableStatement renStmt =
                (AlterTableStatement) parser.parse("ALTER TABLE T RENAME COLUMN A TO B");
        Assertions.assertEquals(java.util.List.of("B"), renStmt.getColumns());
        Assertions.assertTrue(renStmt.getTypes().isEmpty());
        Assertions.assertFalse(renStmt.isIfExists());
        Assertions.assertEquals("A", renStmt.getOldColumn());
        Assertions.assertEquals("B", renStmt.getNewColumn());

        // Read-only streaming rejects TRUNCATE with SQLSTATE_READ_ONLY
        try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                Statement ss = sc.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> ss.executeUpdate("TRUNCATE TABLE T"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, ex.getSQLState());
        }

        // Default AlterTableStatement interface methods
        AlterTableStatement def = new AlterTableStatement() {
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

            @Override
            public boolean isIfExists() {
                return false;
            }
        };
        Assertions.assertEquals(AlterTableStatement.Operation.ADD, def.getOperation());
        Assertions.assertFalse(def.isColumnIfExists());
        Assertions.assertFalse(def.isColumnIfNotExists(0));
        Assertions.assertNull(def.getOldColumn());
        Assertions.assertNull(def.getNewColumn());
    }

    @Test
    void testAlterAddColumnIfNotExists() throws Exception {
        Path xlsx = createWorkbook("add_if_not_exists.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            // Existing column (case-insensitive) is skipped when IF NOT EXISTS is present
            s.executeUpdate("ALTER TABLE T ADD COLUMN IF NOT EXISTS name VARCHAR(32)");
            // New column is added when IF NOT EXISTS is present
            s.executeUpdate("ALTER TABLE T ADD COLUMN IF NOT EXISTS EMAIL VARCHAR(64)");
            // Repeated ADD with IF NOT EXISTS is idempotent
            s.executeUpdate("ALTER TABLE T ADD IF NOT EXISTS email VARCHAR(64)");

            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                ResultSetMetaData md = rs.getMetaData();
                Assertions.assertEquals(5, md.getColumnCount());
                Assertions.assertEquals("EMAIL", md.getColumnName(5));
            }

            // Without IF NOT EXISTS, duplicate column still throws SQLException
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("ALTER TABLE T ADD COLUMN EMAIL VARCHAR(64)"));

            // Mixed ADD expressions: existing with IF NOT EXISTS skipped, existing without throws
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate(
                            "ALTER TABLE T ADD COLUMN IF NOT EXISTS ID INT, ADD COLUMN NOTE VARCHAR(32)"));
        }
    }

    @Test
    void testMultiColumnDrop() throws Exception {
        Path xlsx = createWorkbook("multi_drop.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            // Missing column without IF EXISTS must not partially drop earlier column
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeUpdate("ALTER TABLE T DROP COLUMN NAME, DROP COLUMN NO_SUCH"));
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(4, rs.getMetaData().getColumnCount());
            }

            // Multi-column DROP with mixed IF EXISTS
            s.executeUpdate(
                    "ALTER TABLE T DROP COLUMN NAME, DROP COLUMN IF EXISTS NO_SUCH, DROP COLUMN NOTE");
            try (ResultSet rs = s.executeQuery("SELECT * FROM T ORDER BY ID")) {
                ResultSetMetaData md = rs.getMetaData();
                Assertions.assertEquals(2, md.getColumnCount());
                Assertions.assertEquals("ID", md.getColumnName(1));
                Assertions.assertEquals("FLAG", md.getColumnName(2));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt(1));
                Assertions.assertTrue(rs.getBoolean(2));
            }

            // Dropping the same column twice in one statement skips the second cleanly
            s.executeUpdate("ALTER TABLE T DROP COLUMN FLAG, DROP COLUMN FLAG");
            try (ResultSet rs = s.executeQuery("SELECT * FROM T")) {
                Assertions.assertEquals(1, rs.getMetaData().getColumnCount());
            }

            // Parser metadata assertions for multi-column DROP
            com.sqlsheet.parser.SqlSheetParser parser = new com.sqlsheet.parser.SqlSheetParser();
            AlterTableStatement multiDrop = (AlterTableStatement) parser.parse(
                    "ALTER TABLE IF EXISTS T DROP COLUMN IF EXISTS A, DROP COLUMN B");
            Assertions.assertEquals(AlterTableStatement.Operation.DROP, multiDrop.getOperation());
            Assertions.assertTrue(multiDrop.isIfExists());
            Assertions.assertTrue(multiDrop.getTypes().isEmpty());
            Assertions.assertTrue(multiDrop.isColumnIfExists(0));
            Assertions.assertFalse(multiDrop.isColumnIfExists(1));
            Assertions.assertEquals(java.util.List.of("A", "B"), multiDrop.getColumns());
            Assertions.assertFalse(defDummyIsColumnIfExists(1));
        }
    }

    private static boolean defDummyIsColumnIfExists(int index) {
        AlterTableStatement def = new AlterTableStatement() {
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
                return java.util.List.of();
            }

            @Override
            public boolean isIfExists() {
                return false;
            }
        };
        return def.isColumnIfExists(index);
    }
}
