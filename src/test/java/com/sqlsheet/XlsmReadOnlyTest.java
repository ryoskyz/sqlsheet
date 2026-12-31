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

import com.sqlsheet.vfs.VfsSupport;
import java.io.ByteArrayOutputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.util.Arrays;
import java.util.UUID;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbookType;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests verifying strict read-only support for macro-enabled Excel ({@code .xlsm}) files. */
class XlsmReadOnlyTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static byte[] createSampleXlsmBytes() throws Exception {
        try (XSSFWorkbook wb = new XSSFWorkbook(XSSFWorkbookType.XLSM);
                ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            Sheet sheet = wb.createSheet("Macros");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("NAME");
            Row r1 = sheet.createRow(1);
            r1.createCell(0).setCellValue(1.0);
            r1.createCell(1).setCellValue("alpha");
            wb.write(bos);
            return bos.toByteArray();
        }
    }

    @Test
    void testIsXlsmFileName() {
        Assertions.assertTrue(XlsDriver.isXlsmFileName("report.xlsm"));
        Assertions.assertTrue(XlsDriver.isXlsmFileName("REPORT.XLSM"));
        Assertions.assertFalse(XlsDriver.isXlsmFileName("report.xlsx"));
        Assertions.assertFalse(XlsDriver.isXlsmFileName(null));
    }

    @Test
    void testLocalXlsmReadOnlyAndRejectsMutations(@TempDir Path tempDir) throws Exception {
        Path xlsm = tempDir.resolve("sample.xlsm");
        byte[] original = createSampleXlsmBytes();
        Files.write(xlsm, original);
        String url = "jdbc:xls:" + xlsm.toUri().toASCIIString();

        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Macros")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(1.0, rs.getDouble(1), 1e-9);
            Assertions.assertEquals("alpha", rs.getString(2));
            Assertions.assertFalse(rs.next());

            SQLException createEx =
                    Assertions.assertThrows(
                            SQLException.class,
                            () -> stmt.executeUpdate("CREATE TABLE T (A INT)"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, createEx.getSQLState());
            Assertions.assertFalse(createEx instanceof SQLFeatureNotSupportedException);

            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.execute("DROP TABLE Macros"));

            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeUpdate("INSERT INTO Macros (ID, NAME) VALUES (2, 'beta')"));

            try (PreparedStatement ps =
                    conn.prepareStatement("INSERT INTO Macros (ID, NAME) VALUES (?, ?)")) {
                ps.setDouble(1, 2.0);
                ps.setString(2, "beta");
                Assertions.assertThrows(SQLException.class, ps::execute);
            }
        }

        // Underlying .xlsm file must remain byte-for-byte unchanged
        Assertions.assertTrue(Arrays.equals(original, Files.readAllBytes(xlsm)));

        // readStreaming=true works for .xlsm
        try (Connection conn = DriverManager.getConnection(url + "?readStreaming=true");
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Macros")) {
            Assertions.assertTrue(conn.isReadOnly());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("alpha", rs.getString(2));
        }

        // writeStreaming=true is rejected as read-only policy violation (SQLState 25006)
        SQLException wsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(url + "?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, wsEx.getSQLState());
        Assertions.assertFalse(wsEx instanceof SQLFeatureNotSupportedException);

        // Non-existent and empty .xlsm files are rejected rather than creating .xls bytes
        Path missing = tempDir.resolve("missing.xlsm");
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection("jdbc:xls:" + missing.toUri().toASCIIString()));
        Path empty = tempDir.resolve("empty.xlsm");
        Files.createFile(empty);
        Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection("jdbc:xls:" + empty.toUri().toASCIIString()));
    }

    @Test
    void testVfsXlsmReadOnlyAndValidation() throws Exception {
        String ramUri = "ram:///sqlsheet-xlsm-" + UUID.randomUUID() + ".xlsm";
        String url = "jdbc:xls:" + ramUri;

        // Non-existent VFS .xlsm rejected
        Assertions.assertThrows(SQLException.class, () -> DriverManager.getConnection(url));

        // writeStreaming=true on VFS .xlsm rejected with SQLState 25006
        SQLException vfsWsEx = Assertions.assertThrows(
                SQLException.class,
                () -> DriverManager.getConnection(url + "?writeStreaming=true"));
        Assertions.assertEquals(XlsDriver.SQLSTATE_READ_ONLY, vfsWsEx.getSQLState());

        byte[] data = createSampleXlsmBytes();
        try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
            try (OutputStream out = fileObj.getContent().getOutputStream()) {
                out.write(data);
            }

            try (Connection conn = DriverManager.getConnection(url);
                    Statement stmt = conn.createStatement();
                    ResultSet rs = stmt.executeQuery("SELECT * FROM Macros")) {
                Assertions.assertTrue(conn.isReadOnly());
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("alpha", rs.getString(2));
                Assertions.assertThrows(
                        SQLException.class,
                        () -> stmt.executeUpdate("CREATE TABLE X (A INT)"));
            }
        } finally {
            try (FileObject fileObj = VfsSupport.resolve(ramUri, false)) {
                fileObj.delete();
            }
        }
    }
}
