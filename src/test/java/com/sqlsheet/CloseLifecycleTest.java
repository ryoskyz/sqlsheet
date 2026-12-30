/*
 * Copyright 2026 sqlsheet contributors
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet;

import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Verifies JDBC close idempotency, cascading close, and use-after-close error handling.
 */
class CloseLifecycleTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private Path writeSampleXlsx(Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("lifecycle.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet sheet = wb.createSheet("Items");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("NAME");
            header.createCell(1).setCellValue("QTY");
            Row row = sheet.createRow(1);
            row.createCell(0).setCellValue("apple");
            row.createCell(1).setCellValue(3d);
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        return xlsx;
    }

    @Test
    void testWorkbookConnectionStatementResultSetLifecycle(@TempDir Path tempDir) throws Exception {
        Path xlsx = writeSampleXlsx(tempDir);
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();

        Connection conn = DriverManager.getConnection(url);
        Statement stmt = conn.createStatement();
        ResultSet rs = stmt.executeQuery("SELECT * FROM Items");
        Assertions.assertTrue(rs.next());
        Assertions.assertFalse(rs.isClosed());

        // Double close is a safe no-op
        rs.close();
        rs.close();
        Assertions.assertTrue(rs.isClosed());
        Assertions.assertThrows(SQLException.class, rs::next);
        Assertions.assertThrows(SQLException.class, rs::getMetaData);
        Assertions.assertThrows(SQLException.class, () -> rs.findColumn("NAME"));
        Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble(2));

        // Statement.close() cascades close to cached ResultSet and is idempotent
        ResultSet rs2 = stmt.executeQuery("SELECT * FROM Items");
        Assertions.assertFalse(rs2.isClosed());
        stmt.close();
        stmt.close();
        Assertions.assertTrue(stmt.isClosed());
        Assertions.assertTrue(rs2.isClosed());
        rs2.close();
        Assertions.assertThrows(SQLException.class, stmt::getConnection);
        Assertions.assertThrows(SQLException.class, () -> stmt.executeQuery("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, () -> stmt.execute("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, () -> stmt.executeUpdate("SELECT * FROM Items"));

        // PreparedStatement close lifecycle
        PreparedStatement ps = conn.prepareStatement("SELECT * FROM Items");
        ps.close();
        ps.close();
        Assertions.assertTrue(ps.isClosed());
        Assertions.assertThrows(SQLException.class, ps::execute);
        Assertions.assertThrows(SQLException.class, ps::executeUpdate);
        Assertions.assertThrows(SQLException.class, ps::executeQuery);

        // Connection close lifecycle
        conn.close();
        conn.close();
        Assertions.assertTrue(conn.isClosed());
        Assertions.assertThrows(SQLException.class, conn::createStatement);
        Assertions.assertThrows(SQLException.class, () -> conn.prepareStatement("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, conn::getMetaData);
    }

    @Test
    void testStreamingConnectionStatementResultSetLifecycle(@TempDir Path tempDir) throws Exception {
        Path xlsx = writeSampleXlsx(tempDir);
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true";

        Connection conn = DriverManager.getConnection(url);
        Statement stmt = conn.createStatement();
        ResultSet rs = stmt.executeQuery("SELECT * FROM Items");
        Assertions.assertTrue(rs.next());
        Assertions.assertFalse(rs.isClosed());

        // Double close is a safe no-op and isClosed() reports true
        rs.close();
        rs.close();
        Assertions.assertTrue(rs.isClosed());
        Assertions.assertThrows(SQLException.class, rs::next);
        Assertions.assertThrows(SQLException.class, rs::getMetaData);
        Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getDouble(2));

        // Statement.close() cascades and rejects subsequent calls
        stmt.close();
        stmt.close();
        Assertions.assertTrue(stmt.isClosed());
        Assertions.assertThrows(SQLException.class, stmt::getConnection);
        Assertions.assertThrows(SQLException.class, () -> stmt.executeQuery("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, () -> stmt.execute("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, () -> stmt.executeUpdate("SELECT * FROM Items"));

        // PreparedStatement close lifecycle
        PreparedStatement ps = conn.prepareStatement("SELECT * FROM Items");
        ps.close();
        ps.close();
        Assertions.assertTrue(ps.isClosed());
        Assertions.assertThrows(SQLException.class, ps::execute);
        Assertions.assertThrows(SQLException.class, ps::executeUpdate);
        Assertions.assertThrows(SQLException.class, ps::executeQuery);
        Assertions.assertThrows(SQLException.class, ps::getMetaData);

        // Connection close lifecycle
        conn.close();
        conn.close();
        Assertions.assertTrue(conn.isClosed());
        Assertions.assertThrows(SQLException.class, conn::createStatement);
        Assertions.assertThrows(SQLException.class, () -> conn.prepareStatement("SELECT * FROM Items"));
        Assertions.assertThrows(SQLException.class, conn::getMetaData);
    }

    @Test
    void testResultSetImplDoubleCloseAndUseAfterClose() throws SQLException {
        ResultSetImpl rs = new ResultSetImpl(new Object[] {"NAME", String.class});
        rs.addRow("alpha");
        Assertions.assertTrue(rs.next());
        Assertions.assertFalse(rs.isClosed());

        rs.close();
        rs.close();
        Assertions.assertTrue(rs.isClosed());
        Assertions.assertThrows(SQLException.class, rs::next);
        Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getByte(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getShort(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getInt(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getLong(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getFloat(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getDouble(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getDate(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getTime(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getTimestamp(1)).getMessage());
        Assertions.assertEquals(
                "ResultSet is closed.",
                Assertions.assertThrows(SQLException.class, () -> rs.getBigDecimal(1)).getMessage());
        Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
        Assertions.assertThrows(SQLException.class, () -> rs.getObject("NAME"));
        Assertions.assertThrows(SQLException.class, () -> rs.findColumn("NAME"));
        Assertions.assertThrows(SQLException.class, rs::beforeFirst);
        Assertions.assertThrows(SQLException.class, rs::afterLast);
        Assertions.assertThrows(SQLException.class, rs::first);
        Assertions.assertThrows(SQLException.class, rs::last);
        Assertions.assertThrows(SQLException.class, () -> rs.absolute(0));
        Assertions.assertThrows(SQLException.class, () -> rs.relative(1));
        Assertions.assertThrows(SQLException.class, rs::previous);
    }
}
