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

import com.sqlsheet.ods.OdsCodec;
import com.sqlsheet.vfs.VfsSupport;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.UUID;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for unified 0-sheet workbook lifecycle and {@code doDropTable} cache invalidation. */
class ZeroSheetLifecycleTest {

    @TempDir
    Path tempDir;

    @Test
    void testLazyCreateAutoMkdirAndDeleteOnEmptySave() throws Exception {
        for (String name : new String[] {"book.xlsx", "book.xls", "book.ods"}) {
            Path nestedDir = tempDir.resolve("sub_" + name).resolve("inner");
            Path file = nestedDir.resolve(name);
            String scheme = name.endsWith(".ods") ? "jdbc:ods:" : "jdbc:xls:";
            String url = scheme + file.toUri().toASCIIString();

            // 1. Connect and close without CREATE TABLE -> neither dir nor file created
            try (Connection c = DriverManager.getConnection(url)) {
                Assertions.assertFalse(Files.exists(nestedDir));
                Assertions.assertFalse(Files.exists(file));
            }
            Assertions.assertFalse(Files.exists(nestedDir));
            Assertions.assertFalse(Files.exists(file));

            // 2. Connect, CREATE TABLE + INSERT, close -> parent dir auto-created and file saved
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.executeUpdate("CREATE TABLE T(ID INT, NAME VARCHAR(20))");
                s.executeUpdate("INSERT INTO T(ID, NAME) VALUES (1, 'Alice')");
                Assertions.assertFalse(Files.exists(file));
            }
            Assertions.assertTrue(Files.exists(file));

            // 3. DROP TABLE -> CREATE TABLE on same connection preserves file
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("DROP TABLE T");
                s.execute("CREATE TABLE T2(ID INT)");
                s.executeUpdate("INSERT INTO T2(ID) VALUES (99)");
            }
            Assertions.assertTrue(Files.exists(file));

            // 4. DROP last sheet in transaction: rollback preserves file
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                c.setAutoCommit(false);
                s.execute("DROP TABLE T2");
                c.rollback();
                try (ResultSet rs = s.executeQuery("SELECT ID FROM T2")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(99, rs.getInt(1));
                }
            }
            Assertions.assertTrue(Files.exists(file));

            // 5. DROP last sheet -> commit deletes file; subsequent CREATE TABLE + commit recreates it
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                c.setAutoCommit(false);
                s.execute("DROP TABLE T2");
                c.commit();
                Assertions.assertFalse(Files.exists(file));
                s.execute("CREATE TABLE T3(ID INT)");
                s.executeUpdate("INSERT INTO T3(ID) VALUES (7)");
                c.commit();
                Assertions.assertTrue(Files.exists(file));
            }

            // 6. DROP last sheet with autoCommit=true deletes file on close
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("DROP TABLE T3");
            }
            Assertions.assertFalse(Files.exists(file));
        }
    }

    @Test
    void testPreExistingZeroSheetFileNotDeletedWhenUnmodified() throws Exception {
        for (String name : new String[] {"empty.xlsx", "empty.ods"}) {
            Path file = tempDir.resolve(name);
            boolean isOds = name.endsWith(".ods");
            try (Workbook wb = isOds ? OdsCodec.createEmptyWorkbook() : new XSSFWorkbook();
                    OutputStream out = Files.newOutputStream(file)) {
                if (isOds) {
                    OdsCodec.writeFromWorkbook(wb, out);
                } else {
                    wb.write(out);
                }
            }
            String scheme = isOds ? "jdbc:ods:" : "jdbc:xls:";
            try (Connection c = DriverManager.getConnection(scheme + file.toUri().toASCIIString())) {
                try (ResultSet rs = c.getMetaData().getTables(null, null, "%", null)) {
                    Assertions.assertFalse(rs.next());
                }
            }
            Assertions.assertTrue(Files.exists(file));
        }
    }

    @Test
    void testWriteStreamingAndVfsRamLifecycle() throws Exception {
        // writeStreaming=true without CREATE TABLE creates no file
        Path odsEmpty = tempDir.resolve("ws_dir").resolve("empty.ods");
        try (Connection c = DriverManager.getConnection(
                "jdbc:ods:" + odsEmpty.toUri().toASCIIString() + "?writeStreaming=true")) {
            Assertions.assertFalse(Files.exists(odsEmpty));
        }
        Assertions.assertFalse(Files.exists(odsEmpty));

        // writeStreaming=true with CREATE TABLE auto-creates parent dirs
        Path odsCreated = tempDir.resolve("ws_dir2").resolve("created.ods");
        try (Connection c = DriverManager.getConnection(
                "jdbc:ods:" + odsCreated.toUri().toASCIIString() + "?writeStreaming=true");
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT)");
            s.executeUpdate("INSERT INTO T(ID) VALUES (1)");
        }
        Assertions.assertTrue(Files.exists(odsCreated));

        Path xlsxEmpty = tempDir.resolve("ws_x").resolve("empty.xlsx");
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:" + xlsxEmpty.toUri().toASCIIString() + "?writeStreaming=true")) {
            Assertions.assertFalse(Files.exists(xlsxEmpty));
        }
        Assertions.assertFalse(Files.exists(xlsxEmpty));

        // VFS2 ram:// nested folder creation, deletion, and recreate
        String ramUri = "ram:///zsl-" + UUID.randomUUID() + "/nested/book.xlsx";
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + ramUri);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T(ID INT)");
        }
        try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
            Assertions.assertTrue(fileObj.exists());
            VfsSupport.deleteIfExists(fileObj);
            Assertions.assertFalse(fileObj.exists());
            VfsSupport.deleteIfExists(fileObj); // no-op when absent
        }
        VfsSupport.ensureParentFolder(null);
        VfsSupport.deleteIfExists(null);
    }

    @Test
    void testDropTableInvalidatesStatementCache() throws Exception {
        Path file = tempDir.resolve("cache_drop.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T(ID INT)");
            s.executeUpdate("INSERT INTO T(ID) VALUES (1)");
            try (ResultSet rs = s.executeQuery("SELECT ID FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt(1));
            }
            s.execute("DROP TABLE T");
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT ID FROM T"));
        }
    }
}
