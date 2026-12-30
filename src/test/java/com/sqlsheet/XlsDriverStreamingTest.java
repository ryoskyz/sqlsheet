package com.sqlsheet;

import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.function.Executable;

import java.io.File;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.Statement;
import java.util.Date;

public class XlsDriverStreamingTest {

    @BeforeAll
    public static void loadDriverClass() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    public void testConnect() throws Exception {
        Connection conn = DriverManager.getConnection(
                "jdbc:xls:classpath:/test.xls");
        Statement stmt = conn.createStatement();
        ResultSet results = stmt.executeQuery("SELECT * FROM \"2009\"");
        Assertions.assertEquals(results.getMetaData().getColumnCount(), 3L);
        long count = 0L;
        while (results.next()) {
            Assertions.assertEquals(Double.class, results.getObject(1).getClass());
            Assertions.assertEquals(String.class, results.getObject(2).getClass());
            Assertions.assertEquals(java.sql.Date.class, results.getObject(3).getClass());
            count++;
        }
        Assertions.assertEquals(count, 3L);
        results.close();
        stmt.close();
        conn.close();
    }

    @Test
    public void testXlsConnectReadStream() throws Exception {
        Assertions.assertThrows(java.sql.SQLException.class, new Executable() {
            @Override
            public void execute() throws Throwable {
                Connection conn = DriverManager
                        .getConnection(
                                "jdbc:xls:classpath:/test.xls?readStreaming=true");
            }
        });
    }

    @Test
    public void testXlsxConnectReadStream() throws Exception {
        Connection conn = DriverManager
                .getConnection(
                        "jdbc:xls:classpath:/test.xlsx?readStreaming=true");
        Statement stmt = conn.createStatement();
        ResultSet results = stmt.executeQuery("SELECT * FROM \"2009\"");
        Assertions.assertEquals(3L, results.getMetaData().getColumnCount());
        long count = 0L;
        while (results.next()) {
            Assertions.assertEquals(Double.class, results.getObject(1).getClass());
            Assertions.assertEquals(String.class, results.getObject(2).getClass());
            Assertions.assertEquals(java.sql.Date.class, results.getObject(3).getClass());
            count++;
        }
        Assertions.assertEquals(3L, count);
        results.close();
        stmt.close();
        conn.close();
    }

    @Test
    public void testXlsxConnectReadStreamBigTable() throws Exception {
        Connection conn = DriverManager.getConnection(
                "jdbc:xls:classpath:/big-grid.xlsx?readStreaming=true");
        Statement stmt = conn.createStatement();
        ResultSet results = stmt.executeQuery("SELECT * FROM \"Big Grid\"");
        Assertions.assertEquals(20L, results.getMetaData().getColumnCount());
        long count = 0L;
        while (results.next()) {
            Assertions.assertEquals(String.class, results.getObject(1).getClass());
            Assertions.assertEquals(Double.class, results.getObject(2).getClass());
            Assertions.assertEquals(Double.class, results.getObject(3).getClass());
            Assertions.assertEquals(Double.class, results.getObject(4).getClass());
            Assertions.assertEquals(java.sql.Date.class, results.getObject(5).getClass());
            count++;
        }
        Assertions.assertEquals(65535L, count);
        results.close();
        stmt.close();
        conn.close();
    }

    @Test
    public void testXlsConnectWriteStream() throws Exception {
        File test = File.createTempFile("testXlsConnectWriteStream", ".xlsx");
        test.deleteOnExit();
        try (InputStream in = ClassLoader.getSystemResourceAsStream("test.xlsx")) {
            Assertions.assertNotNull(in);
            Files.copy(in, test.toPath(), StandardCopyOption.REPLACE_EXISTING);
        }

        try (Connection writeConnection = DriverManager
                .getConnection("jdbc:xls:file:" + test.getPath() + "?writeStreaming=true");
                Statement writeStatement = writeConnection.createStatement()) {
            writeStatement.executeUpdate(
                    "CREATE TABLE TEST_INSERT(COL1 INT, COL2 VARCHAR(255), COL3 DATE)");
            try (PreparedStatement writeStatement2 = writeConnection
                    .prepareStatement("INSERT INTO TEST_INSERT(COL1, COL2, COL3) VALUES(?,?,?)")) {
                for (int i = 0; i < 3; i++) {
                    writeStatement2.setDouble(1, i);
                    writeStatement2.setString(2, "Row" + i);
                    writeStatement2.setDate(3, new java.sql.Date(new Date().getTime()));
                    writeStatement2.execute();
                }
            }
        }

        try (Connection readConnection = DriverManager
                .getConnection("jdbc:xls:file:" + test.getPath() + "?readStreaming=true");
                Statement readStatement = readConnection.createStatement();
                ResultSet results = readStatement.executeQuery("SELECT * FROM TEST_INSERT")) {
            Assertions.assertEquals(3L, results.getMetaData().getColumnCount());
            long count = 0L;
            while (results.next()) {
                Assertions.assertEquals(Double.class, results.getObject(1).getClass());
                Assertions.assertEquals(String.class, results.getObject(2).getClass());
                Assertions.assertEquals(java.sql.Date.class, results.getObject(3).getClass());
                count++;
            }
            Assertions.assertEquals(3L, count);
        }

        try (Connection readConnection2 =
                DriverManager.getConnection("jdbc:xls:file:" + test.getPath());
                Statement readStatement2 = readConnection2.createStatement();
                ResultSet results2 = readStatement2.executeQuery("SELECT * FROM TEST_INSERT")) {
            Assertions.assertEquals(3L, results2.getMetaData().getColumnCount());
            long count2 = 0L;
            while (results2.next()) {
                Assertions.assertEquals(Double.class, results2.getObject(1).getClass());
                Assertions.assertEquals(String.class, results2.getObject(2).getClass());
                Assertions.assertEquals(java.sql.Date.class, results2.getObject(3).getClass());
                count2++;
            }
            Assertions.assertEquals(3L, count2);
        }
    }

    @Test
    public void testXlsxWriteStreamOverFlushWindow() throws Exception {
        File test = File.createTempFile("testXlsxWriteStreamLarge", ".xlsx");
        test.deleteOnExit();
        int totalRows = 1050;

        try (Connection writeConnection = DriverManager
                .getConnection("jdbc:xls:file:" + test.getPath() + "?writeStreaming=true");
                Statement writeStatement = writeConnection.createStatement()) {
            writeStatement.executeUpdate("CREATE TABLE LARGE_OUT(ID INT, LABEL VARCHAR(100))");
            try (PreparedStatement insert = writeConnection
                    .prepareStatement("INSERT INTO LARGE_OUT(ID, LABEL) VALUES(?,?)")) {
                for (int i = 0; i < totalRows; i++) {
                    insert.setDouble(1, i);
                    insert.setString(2, "Item-" + i);
                    insert.execute();
                }
            }
        }

        try (Connection readConnection = DriverManager
                .getConnection("jdbc:xls:file:" + test.getPath() + "?readStreaming=true");
                Statement readStatement = readConnection.createStatement();
                ResultSet results = readStatement.executeQuery("SELECT * FROM LARGE_OUT")) {
            long count = 0L;
            while (results.next()) {
                Assertions.assertEquals(count, results.getDouble(1), 1e-9);
                Assertions.assertEquals("Item-" + count, results.getString(2));
                count++;
            }
            Assertions.assertEquals(totalRows, count);
        }
    }

    @Test
    public void testWriteStreamingRejectedForXlsAndOds(
            @org.junit.jupiter.api.io.TempDir java.nio.file.Path tempDir) {
        java.nio.file.Path xlsPath = tempDir.resolve("unsupported.xls");
        java.nio.file.Path odsPath = tempDir.resolve("unsupported.ods");

        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class,
                () -> DriverManager.getConnection(
                        "jdbc:xls:" + xlsPath.toUri().toASCIIString() + "?writeStreaming=true"));
        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class,
                () -> DriverManager.getConnection(
                        "jdbc:ods:" + odsPath.toUri().toASCIIString() + "?writeStreaming=true"));
        Assertions.assertThrows(
                java.sql.SQLFeatureNotSupportedException.class,
                () -> DriverManager.getConnection(
                        "jdbc:xls:" + odsPath.toUri().toASCIIString() + "?writeStreaming=true"));

        Assertions.assertFalse(java.nio.file.Files.exists(xlsPath));
        Assertions.assertFalse(java.nio.file.Files.exists(odsPath));
    }
}
