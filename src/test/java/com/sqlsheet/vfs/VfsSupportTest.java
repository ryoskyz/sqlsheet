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
package com.sqlsheet.vfs;

import com.sqlsheet.XlsDriver;
import com.sqlsheet.ods.OdsCodec;
import com.sqlsheet.stream.XlsStreamConnection;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Properties;
import java.util.UUID;
import java.util.logging.Logger;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import org.apache.commons.vfs2.FileName;
import org.apache.commons.vfs2.FileObject;
import org.apache.commons.vfs2.FileSystemException;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Unit and JDBC integration tests for direct Apache Commons VFS 2 support. */
class VfsSupportTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static String uniqueRamUri(String suffix) {
        return "ram:///sqlsheet-test-" + UUID.randomUUID() + suffix;
    }

    @Test
    void testUriValidationAndHelpers() throws IOException {
        Assertions.assertEquals("", VfsSupport.redactUri(null));
        Assertions.assertEquals(
                "sftp://alice:***@example.com/book.xlsx",
                VfsSupport.redactUri("sftp://alice:s3cr3t@example.com/book.xlsx"));
        Assertions.assertEquals(
                "ram:///plain.xlsx", VfsSupport.redactUri("ram:///plain.xlsx"));

        Assertions.assertThrows(IOException.class, () -> VfsSupport.resolve(null, false));
        Assertions.assertThrows(IOException.class, () -> VfsSupport.resolve("   ", false));
        Assertions.assertThrows(
                IOException.class, () -> VfsSupport.resolve("ram:///a\0b.xlsx", false));
        Assertions.assertThrows(
                IOException.class, () -> VfsSupport.resolve("no-scheme.xlsx", false));
        Assertions.assertThrows(
                IOException.class, () -> VfsSupport.resolve("zip:", false));

        // Remote schemes rejected by default (including nested archive layers)
        Assertions.assertThrows(
                IOException.class, () -> VfsSupport.resolve("http://example.com/a.xlsx", false));
        Assertions.assertThrows(
                IOException.class,
                () -> VfsSupport.resolve("zip:http://example.com/a.zip!/book.xlsx", false));
        IOException redacted =
                Assertions.assertThrows(
                        IOException.class,
                        () -> VfsSupport.resolve("sftp://alice:pw@example.com/a.xlsx", false));
        Assertions.assertFalse(redacted.getMessage().contains("pw"));

        // allowRemote=true bypasses the scheme guard (fails only on missing provider/host)
        Assertions.assertThrows(
                IOException.class,
                () -> VfsSupport.resolve("unknownscheme://alice:pw@host/a.xlsx", true));

        Assertions.assertFalse(VfsSupport.isWritable(null));
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> VfsSupport.writeWorkbook(null, new XSSFWorkbook(), false));
        try (FileObject ram = VfsSupport.resolve(uniqueRamUri(".xlsx"), false)) {
            Assertions.assertTrue(VfsSupport.isWritable(ram));
            Assertions.assertThrows(
                    IllegalArgumentException.class,
                    () -> VfsSupport.writeWorkbook(ram, null, false));
        }

        // closeQuietly accepts null and swallows FileSystemException safely
        VfsSupport.closeQuietly(null, null);
        VfsSupport.closeQuietly(null, Logger.getLogger(VfsSupportTest.class.getName()));

        FileObject failingFile =
                (FileObject) java.lang.reflect.Proxy.newProxyInstance(
                        FileObject.class.getClassLoader(),
                        new Class<?>[] {FileObject.class},
                        (proxy, method, args) -> {
                            if ("close".equals(method.getName())) {
                                throw new FileSystemException("boom");
                            }
                            if ("getName".equals(method.getName())) {
                                return java.lang.reflect.Proxy.newProxyInstance(
                                        FileName.class.getClassLoader(),
                                        new Class<?>[] {FileName.class},
                                        (p2, m2, a2) -> "getURI".equals(m2.getName())
                                                ? "sftp://u:p@host/book.xlsx"
                                                : null);
                            }
                            return null;
                        });
        VfsSupport.closeQuietly(failingFile, Logger.getLogger(VfsSupportTest.class.getName()));
        VfsSupport.closeQuietly(failingFile, null);
    }

    @Test
    void testRamXlsxXlsAndOdsRoundTripWithoutVfsPrefix() throws Exception {
        for (String ext : new String[] {".xlsx", ".xls", ".ods"}) {
            String ramUri = uniqueRamUri(ext);
            String scheme = ".ods".equals(ext) ? "jdbc:ods:" : "jdbc:xls:";
            String jdbcUrl = scheme + ramUri;

            try (Connection conn = DriverManager.getConnection(jdbcUrl);
                    Statement stmt = conn.createStatement()) {
                Assertions.assertFalse(conn.isReadOnly());
                stmt.executeUpdate("CREATE TABLE ITEMS (ID DOUBLE, LABEL VARCHAR)");
                try (PreparedStatement ps =
                        conn.prepareStatement("INSERT INTO ITEMS (ID, LABEL) VALUES (?, ?)")) {
                    ps.setDouble(1, 1.0);
                    ps.setString(2, "one" + ext);
                    ps.execute();
                }
            }

            try (Connection conn = DriverManager.getConnection(jdbcUrl);
                    Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM ITEMS")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1.0, rs.getDouble(1), 1e-9);
                Assertions.assertEquals("one" + ext, rs.getString(2));
                Assertions.assertFalse(rs.next());
            } finally {
                try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
                    fileObj.delete();
                }
            }
        }
    }

    @Test
    void testZipArchiveReadOnlyXlsxAndOdsWithoutVfsPrefix(@TempDir Path tempDir) throws Exception {
        Path archive = tempDir.resolve("books.zip");
        byte[] xlsxBytes;
        try (Workbook wb = new XSSFWorkbook();
                ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            Sheet s = wb.createSheet("Z");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("NAME");
            s.createRow(1).createCell(0).setCellValue("from-zip-xlsx");
            wb.write(bos);
            xlsxBytes = bos.toByteArray();
        }
        byte[] odsBytes;
        try (Workbook wb = OdsCodec.createEmptyWorkbook();
                ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            Sheet s = wb.createSheet("Z");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("NAME");
            s.createRow(1).createCell(0).setCellValue("from-zip-ods");
            OdsCodec.writeFromWorkbook(wb, bos);
            odsBytes = bos.toByteArray();
        }

        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(archive.toFile()))) {
            zos.putNextEntry(new ZipEntry("book.xlsx"));
            zos.write(xlsxBytes);
            zos.closeEntry();
            zos.putNextEntry(new ZipEntry("book.ods"));
            zos.write(odsBytes);
            zos.closeEntry();
        }

        String zipBase = "zip:" + archive.toUri().toASCIIString() + "!/";
        try (Connection conn = DriverManager.getConnection("jdbc:xls:" + zipBase + "book.xlsx");
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Z")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("from-zip-xlsx", rs.getString(1));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("CREATE TABLE T (A INT)"));
        }

        try (Connection conn = DriverManager.getConnection("jdbc:ods:" + zipBase + "book.ods");
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Z")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("from-zip-ods", rs.getString(1));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("INSERT INTO Z (NAME) VALUES ('x')"));
        }
        SQLException zipWsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(
                        "jdbc:xls:" + zipBase + "book.xlsx?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, zipWsEx.getSQLState());
        SQLException zipOdsWsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(
                        "jdbc:ods:" + zipBase + "book.ods?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, zipOdsWsEx.getSQLState());
    }

    @Test
    void testVfsStreamingReadAndWrite() throws Exception {
        String ramXlsx = uniqueRamUri(".xlsx");
        String writeUrl = "jdbc:xls:" + ramXlsx + "?writeStreaming=true";

        try (Connection conn = DriverManager.getConnection(writeUrl);
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE S (ID DOUBLE, TXT VARCHAR)");
            try (PreparedStatement ps =
                    conn.prepareStatement("INSERT INTO S (ID, TXT) VALUES (?, ?)")) {
                ps.setDouble(1, 10.0);
                ps.setString(2, "streamed");
                ps.execute();
            }
        }

        // Re-open existing non-empty workbook with writeStreaming=true (logs warning path)
        try (Connection conn = DriverManager.getConnection(writeUrl)) {
            Assertions.assertFalse(conn.isReadOnly());
        }

        String readUrl = "jdbc:xls:" + ramXlsx + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(readUrl);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM S")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(10.0, rs.getDouble(1), 1e-9);
            Assertions.assertEquals("streamed", rs.getString(2));
        } finally {
            try (FileObject fileObj = VfsSupport.resolve(ramXlsx, false)) {
                fileObj.delete();
            }
        }

        String ramOds = uniqueRamUri(".ods");
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection("jdbc:ods:" + ramOds + "?readStreaming=true"));

        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> new XlsStreamConnection((ByteArrayInputStream) null, new Properties()));
        Assertions.assertThrows(
                SQLException.class, () -> DriverManager.getConnection("jdbc:xls:no-scheme.xlsx"));
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(
                        "jdbc:xls:http://user:secret@example.com/book.xlsx"));
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(
                        "jdbc:xls:unknownscheme://user:secret@host/book.xlsx?allowRemote=true"));
    }
}
