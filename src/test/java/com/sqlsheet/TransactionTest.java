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
                XlsConnection xconn = (XlsConnection) conn;
                Assertions.assertFalse(xconn.getWriteRequired());
                Assertions.assertEquals("tx" + ext, xconn.getSourceBaseName());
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
                Assertions.assertTrue(xconn.getWriteRequired());
                try (PreparedStatement ps =
                        conn.prepareStatement("INSERT INTO TX (ID, NAME) VALUES (?, ?)")) {
                    ps.setDouble(1, 1.0);
                    ps.setString(2, "committed");
                    ps.execute();
                }
                conn.commit();
                Assertions.assertFalse(xconn.getWriteRequired());
                Assertions.assertEquals(1, countRows(url, "TX"));

                // Uncommitted insert rolled back on same Statement, PreparedStatement, AND fresh connection
                stmt.executeUpdate("INSERT INTO TX (ID, NAME) VALUES (2, 'rolled-back')");
                Assertions.assertEquals(2, countRowsOnStatement(stmt, "TX"));
                try (PreparedStatement psRead = conn.prepareStatement("SELECT * FROM TX");
                        ResultSet rsBefore = psRead.executeQuery()) {
                    int n = 0;
                    while (rsBefore.next()) {
                        n++;
                    }
                    Assertions.assertEquals(2, n);
                    conn.rollback();
                    try (ResultSet rsAfter = psRead.executeQuery()) {
                        int nAfter = 0;
                        while (rsAfter.next()) {
                            nAfter++;
                        }
                        Assertions.assertEquals(1, nAfter);
                    }
                }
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
            SQLException wsAc = Assertions.assertThrows(
                    SQLException.class, () -> conn.setAutoCommit(false));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, wsAc.getSQLState());
        }

        try (Connection ro = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx")) {
            SQLException roAc = Assertions.assertThrows(
                    SQLException.class, () -> ro.setAutoCommit(false));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, roAc.getSQLState());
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
            wb.createSheet("S");
            failCommit.setAutoCommit(false);
            failCommit.setWriteRequired(true);
            Assertions.assertThrows(SQLException.class, failCommit::commit);
        }
    }

    @Test
    void testSavepointsUnnamedNamedRollbackAndRelease(@TempDir Path tempDir) throws Exception {
        for (String ext : new String[] {".xlsx", ".ods"}) {
            Path file = tempDir.resolve("sp" + ext);
            String scheme = ".ods".equals(ext) ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString();

            try (Connection conn = DriverManager.getConnection(url);
                    Statement stmt = conn.createStatement()) {
                // Savepoints rejected when autoCommit=true
                Assertions.assertThrows(SQLException.class, conn::setSavepoint);
                Assertions.assertThrows(SQLException.class, () -> conn.setSavepoint("s"));
                Assertions.assertThrows(SQLException.class, () -> conn.rollback(null));
                Assertions.assertThrows(SQLException.class, () -> conn.releaseSavepoint(null));

                conn.setAutoCommit(false);
                Assertions.assertThrows(SQLException.class, () -> conn.setSavepoint(null));
                Assertions.assertThrows(SQLException.class, () -> conn.setSavepoint("   "));
                Assertions.assertThrows(SQLException.class, () -> conn.rollback(null));

                stmt.executeUpdate("CREATE TABLE SP (ID DOUBLE)");
                stmt.executeUpdate("INSERT INTO SP (ID) VALUES (1)");
                java.sql.Savepoint sp1 = conn.setSavepoint();
                Assertions.assertTrue(sp1.getSavepointId() >= 1);
                Assertions.assertThrows(SQLException.class, sp1::getSavepointName);

                stmt.executeUpdate("INSERT INTO SP (ID) VALUES (2)");
                java.sql.Savepoint sp2 = conn.setSavepoint("after_two");
                Assertions.assertEquals("after_two", sp2.getSavepointName());
                Assertions.assertThrows(SQLException.class, sp2::getSavepointId);

                stmt.executeUpdate("INSERT INTO SP (ID) VALUES (3)");
                java.sql.Savepoint sp3 = conn.setSavepoint("after_three");
                Assertions.assertEquals(3, countRowsOnStatement(stmt, "SP"));

                // Roll back to sp2 (keeps row 1 & 2, keeps sp2 active, removes sp3)
                conn.rollback(sp2);
                Assertions.assertEquals(2, countRowsOnStatement(stmt, "SP"));
                Assertions.assertThrows(SQLException.class, () -> conn.releaseSavepoint(sp3));

                // Roll back to sp1 (keeps row 1 only, removes sp2)
                conn.rollback(sp1);
                Assertions.assertEquals(1, countRowsOnStatement(stmt, "SP"));
                Assertions.assertThrows(SQLException.class, () -> conn.rollback(sp2));

                // Re-insert and roll back to sp1 again (sp1 stays reusable)
                stmt.executeUpdate("INSERT INTO SP (ID) VALUES (4)");
                Assertions.assertEquals(2, countRowsOnStatement(stmt, "SP"));
                conn.rollback(sp1);
                Assertions.assertEquals(1, countRowsOnStatement(stmt, "SP"));

                // Release sp1 invalidates it while keeping row 1 pending for commit
                conn.releaseSavepoint(sp1);
                Assertions.assertThrows(SQLException.class, () -> conn.releaseSavepoint(sp1));
                conn.commit();
            }
            Assertions.assertEquals(1, countRows(url, "SP"));
        }

        // Savepoints cleared on commit(), rollback(), and setAutoCommit(true)
        String ramUrl = "jdbc:xls:ram:///sqlsheet-sp-clear-" + UUID.randomUUID() + ".xlsx";
        try (Connection conn = DriverManager.getConnection(ramUrl);
                Statement stmt = conn.createStatement()) {
            conn.setAutoCommit(false);
            stmt.executeUpdate("CREATE TABLE T (ID DOUBLE)");
            java.sql.Savepoint sp = conn.setSavepoint("before_commit");
            conn.commit();
            Assertions.assertThrows(SQLException.class, () -> conn.rollback(sp));

            java.sql.Savepoint sp2 = conn.setSavepoint("before_rollback");
            conn.rollback();
            Assertions.assertThrows(SQLException.class, () -> conn.releaseSavepoint(sp2));

            java.sql.Savepoint u1 = conn.setSavepoint();
            java.sql.Savepoint u2 = conn.setSavepoint();
            Assertions.assertEquals(u1.getSavepointId() + 1, u2.getSavepointId());
            conn.setAutoCommit(true);
            conn.setAutoCommit(false);
            Assertions.assertThrows(SQLException.class, () -> conn.rollback(u1));
            Assertions.assertThrows(SQLException.class, () -> conn.releaseSavepoint(u2));
        }
    }

    @Test
    void testAtomicWriteValidationAndVfsStaging(@TempDir Path tempDir) throws Exception {
        byte[] payload = "abc".getBytes(java.nio.charset.StandardCharsets.UTF_8);
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> com.sqlsheet.vfs.VfsSupport.writeBytesAtomically((Path) null, payload));
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(tempDir.resolve("a.bin"), null));
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(
                        (org.apache.commons.vfs2.FileObject) null, payload));

        String ramUri = "ram:///sqlsheet-atomic-" + UUID.randomUUID() + ".bin";
        try (org.apache.commons.vfs2.FileObject fileObj =
                com.sqlsheet.vfs.VfsSupport.resolve(ramUri, false)) {
            Assertions.assertThrows(
                    IllegalArgumentException.class,
                    () -> com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(fileObj, null));
            com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(fileObj, payload);
            try (java.io.InputStream in = fileObj.getContent().getInputStream()) {
                Assertions.assertArrayEquals(payload, in.readAllBytes());
            }
            fileObj.delete();
        }

        // FileObject proxy with parent == null uses direct write path
        java.io.ByteArrayOutputStream directOut = new java.io.ByteArrayOutputStream();
        org.apache.commons.vfs2.FileContent directContent =
                (org.apache.commons.vfs2.FileContent) java.lang.reflect.Proxy.newProxyInstance(
                        org.apache.commons.vfs2.FileContent.class.getClassLoader(),
                        new Class<?>[] {org.apache.commons.vfs2.FileContent.class},
                        (p, m, a) -> "getOutputStream".equals(m.getName()) ? directOut : null);
        org.apache.commons.vfs2.FileName customName =
                (org.apache.commons.vfs2.FileName) java.lang.reflect.Proxy.newProxyInstance(
                        org.apache.commons.vfs2.FileName.class.getClassLoader(),
                        new Class<?>[] {org.apache.commons.vfs2.FileName.class},
                        (p, m, a) -> "getScheme".equals(m.getName()) ? "custom" : "custom:///x");
        org.apache.commons.vfs2.FileObject noParentTarget =
                (org.apache.commons.vfs2.FileObject) java.lang.reflect.Proxy.newProxyInstance(
                        org.apache.commons.vfs2.FileObject.class.getClassLoader(),
                        new Class<?>[] {org.apache.commons.vfs2.FileObject.class},
                        (p, m, a) -> {
                            if ("getName".equals(m.getName())) {
                                return customName;
                            }
                            if ("getParent".equals(m.getName())) {
                                return null;
                            }
                            if ("getContent".equals(m.getName())) {
                                return directContent;
                            }
                            return null;
                        });
        com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(noParentTarget, payload);
        Assertions.assertArrayEquals(payload, directOut.toByteArray());

        // Verify FileObject with file: scheme delegates to local atomic write path
        Path localTarget = tempDir.resolve("via_vfs_local.bin");
        try (org.apache.commons.vfs2.FileObject localFileObj =
                com.sqlsheet.vfs.VfsSupport.resolve(localTarget.toUri().toASCIIString(), false)) {
            com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(localFileObj, payload);
        }
        Assertions.assertArrayEquals(payload, java.nio.file.Files.readAllBytes(localTarget));

        // Verify local root path with no parent directory throws IOException
        Assertions.assertThrows(
                java.io.IOException.class,
                () -> com.sqlsheet.vfs.VfsSupport.writeBytesAtomically(
                        tempDir.getRoot(), payload));

        // Savepoint snapshot IOException & rollback close IOException
        int[] writeCalls = {0};
        try (Workbook realWb = new XSSFWorkbook()) {
            Workbook flakyWb =
                    (Workbook) java.lang.reflect.Proxy.newProxyInstance(
                            Workbook.class.getClassLoader(),
                            new Class<?>[] {Workbook.class},
                            (p, m, a) -> {
                                if ("write".equals(m.getName())) {
                                    writeCalls[0]++;
                                    if (writeCalls[0] >= 2) {
                                        throw new java.io.IOException("snap fail");
                                    }
                                    realWb.write((java.io.OutputStream) a[0]);
                                    return null;
                                }
                                if ("close".equals(m.getName())) {
                                    throw new java.io.IOException("close fail");
                                }
                                return m.invoke(realWb, a);
                            });
            try (XlsConnection c =
                    new XlsConnection(
                            flakyWb, tempDir.resolve("flaky.xlsx").toFile(), new Properties())) {
                c.setAutoCommit(false);
                Assertions.assertThrows(SQLException.class, c::setSavepoint);
                c.setWriteRequired(true);
                c.rollback(); // triggers previous.close() IOException path
            }
        }
    }
}
