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

import java.io.File;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.util.Properties;
import java.util.UUID;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests verifying JDBC transaction semantics ({@code autoCommit}, {@code commit}, {@code rollback}). */
class TransactionTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static int countRows(String jdbcUrl, String table) throws SQLException {
        try (Connection c = DriverManager.getConnection(jdbcUrl);
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM " + table)) {
            int n = 0;
            while (rs.next()) {
                n++;
            }
            return n;
        }
    }

    private static int countRowsOnStatement(Statement s, String table) throws SQLException {
        try (ResultSet rs = s.executeQuery("SELECT * FROM " + table)) {
            int n = 0;
            while (rs.next()) {
                n++;
            }
            return n;
        }
    }

    @Test
    void testCommitRollbackAndCloseDiscardAcrossFormats(@TempDir Path tempDir) throws Exception {
        for (String ext : new String[] {".xlsx", ".xls", ".ods"}) {
            Path file = tempDir.resolve("tx" + ext);
            String scheme = ".ods".equals(ext) ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString();

            try (Connection conn = DriverManager.getConnection(url);
                    Statement stmt = conn.createStatement()) {
                Assertions.assertTrue(conn.getAutoCommit());
                Assertions.assertThrows(SQLException.class, conn::commit);
                Assertions.assertThrows(SQLException.class, conn::rollback);

                conn.setAutoCommit(false);
                conn.setAutoCommit(false); // no-op
                Assertions.assertFalse(conn.getAutoCommit());

                // No-op commit/rollback when clean
                conn.commit();
                conn.rollback();

                stmt.executeUpdate("CREATE TABLE TX (ID DOUBLE, NAME VARCHAR)");
                try (PreparedStatement ps =
                        conn.prepareStatement("INSERT INTO TX (ID, NAME) VALUES (?, ?)")) {
                    ps.setDouble(1, 1.0);
                    ps.setString(2, "committed");
                    ps.execute();
                }
                conn.commit();
                Assertions.assertEquals(1, countRows(url, "TX"));

                // Uncommitted insert rolled back on same Statement AND fresh connection
                stmt.executeUpdate("INSERT INTO TX (ID, NAME) VALUES (2, 'rolled-back')");
                Assertions.assertEquals(2, countRowsOnStatement(stmt, "TX"));
                conn.rollback();
                Assertions.assertEquals(1, countRowsOnStatement(stmt, "TX"));
                Assertions.assertEquals(1, countRows(url, "TX"));

                // Uncommitted insert discarded on close()
                stmt.executeUpdate("INSERT INTO TX (ID, NAME) VALUES (3, 'discarded-on-close')");
                Assertions.assertEquals(2, countRowsOnStatement(stmt, "TX"));
            }
            Assertions.assertEquals(1, countRows(url, "TX"));
        }
    }

    @Test
    void testSetAutoCommitTrueCommitsPendingAndVfsRamWorks() throws Exception {
        String url = "jdbc:xls:ram:///sqlsheet-tx-" + UUID.randomUUID() + ".xlsx";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            conn.setAutoCommit(false);
            stmt.executeUpdate("CREATE TABLE TX (ID DOUBLE)");
            stmt.executeUpdate("INSERT INTO TX (ID) VALUES (1)");
            // Switching false -> true commits pending changes
            conn.setAutoCommit(true);
            Assertions.assertTrue(conn.getAutoCommit());
        }
        Assertions.assertEquals(1, countRows(url, "TX"));

        // Switching false -> true with no pending writes does not fail
        try (Connection conn = DriverManager.getConnection(url)) {
            conn.setAutoCommit(false);
            conn.setAutoCommit(true);
            Assertions.assertTrue(conn.getAutoCommit());
        }
    }

    @Test
    void testDirectFileBackedConnectionCommit(@TempDir Path tempDir) throws Exception {
        File file = tempDir.resolve("direct.xlsx").toFile();
        try (Workbook wb = new XSSFWorkbook();
                XlsConnection conn = new XlsConnection(wb, file, new Properties())) {
            conn.setAutoCommit(false);
            try (Statement stmt = conn.createStatement()) {
                stmt.executeUpdate("CREATE TABLE D (ID DOUBLE)");
                stmt.executeUpdate("INSERT INTO D (ID) VALUES (9)");
            }
            conn.commit();
            Assertions.assertTrue(file.exists() && file.length() > 0);
        }
        Assertions.assertEquals(1, countRows("jdbc:xls:" + file.toURI().toASCIIString(), "D"));
    }

    @Test
    void testUnsupportedModesAndClosedConnection(@TempDir Path tempDir) throws Exception {
        Path streamFile = tempDir.resolve("stream.xlsx");
        try (Connection conn =
                DriverManager.getConnection(
                        "jdbc:xls:" + streamFile.toUri().toASCIIString() + "?writeStreaming=true")) {
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class, () -> conn.setAutoCommit(false));
        }

        try (Connection ro = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx")) {
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class, () -> ro.setAutoCommit(false));
        }

        Path closedFile = tempDir.resolve("closed.xlsx");
        Connection closed =
                DriverManager.getConnection("jdbc:xls:" + closedFile.toUri().toASCIIString());
        closed.close();
        Assertions.assertThrows(SQLException.class, () -> closed.setAutoCommit(false));
        Assertions.assertThrows(SQLException.class, closed::commit);
        Assertions.assertThrows(SQLException.class, closed::rollback);

        // Snapshot IOException during setAutoCommit(false)
        Workbook writeFailWb =
                (Workbook) java.lang.reflect.Proxy.newProxyInstance(
                        Workbook.class.getClassLoader(),
                        new Class<?>[] {Workbook.class},
                        (proxy, method, args) -> {
                            if ("write".equals(method.getName())) {
                                throw new java.io.IOException("write failed");
                            }
                            return null;
                        });
        try (XlsConnection failSnap =
                new XlsConnection(
                        writeFailWb, tempDir.resolve("fail_snap.xlsx").toFile(), new Properties())) {
            Assertions.assertThrows(SQLException.class, () -> failSnap.setAutoCommit(false));
        }

        // Commit IOException when save target is a directory
        File dirTarget = tempDir.resolve("as_dir").toFile();
        Assertions.assertTrue(dirTarget.mkdir());
        try (Workbook wb = new XSSFWorkbook();
                XlsConnection failCommit = new XlsConnection(wb, dirTarget, new Properties())) {
            failCommit.setAutoCommit(false);
            failCommit.setWriteRequired(true);
            Assertions.assertThrows(SQLException.class, failCommit::commit);
        }
    }
}
