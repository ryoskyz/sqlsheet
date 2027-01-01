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

import com.sqlsheet.parser.SqlSheetParser;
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
 * Targeted tests covering remaining reachable {@code NO_COVERAGE} branches from {@code v7.2.1-fork.12} PITest.
 */
class PitestHardeningFork13Test {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testUpdateWithJoinRejectedAndPreparedInsertBatch() throws Exception {
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("UPDATE T JOIN U ON T.ID = U.ID SET T.NAME = U.NAME"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("UPDATE T SET NAME = 'x' FROM U WHERE T.ID = U.ID"));

        Path xlsx = tempDir.resolve("prep_ins.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(20))");
            try (PreparedStatement ps = c.prepareStatement("INSERT INTO T (ID, NAME) VALUES (?, ?)")) {
                ps.setInt(1, 1);
                ps.setString(2, "alpha");
                Assertions.assertEquals(1, ps.executeUpdate());
                ps.setInt(1, 2);
                ps.setString(2, "beta");
                ps.addBatch();
                int[] counts = ps.executeBatch();
                Assertions.assertArrayEquals(new int[] {1}, counts);
            }
            try (ResultSet rs = s.executeQuery("SELECT COUNT(*) FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2L, rs.getLong(1));
            }
        }
    }

    @Test
    void testBlankFormulaAndBooleanFormulaAccess() throws Exception {
        Path xlsx = tempDir.resolve("blank_formula.xlsx");
        try (Workbook wb = new XSSFWorkbook();
                FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
            Sheet sheet = wb.createSheet("T");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("A");
            header.createCell(1).setCellValue("B");
            Row r1 = sheet.createRow(1);
            r1.createCell(0).setCellValue(true);
            r1.createCell(1).setCellValue("seed");
            Row r2 = sheet.createRow(2);
            r2.createCell(0).setCellFormula("TRUE");
            r2.createCell(1).setCellFormula("IF(TRUE, \"\", \"x\")");
            Row r3 = sheet.createRow(3);
            r3.createCell(0).setCellFormula("1=1");
            r3.createCell(1).setCellValue("done");
            wb.write(fos);
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM T")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean(1));
            Assertions.assertEquals("seed", rs.getString(2));
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean(1));
            Assertions.assertEquals("", rs.getString(2));
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean(1));
            Assertions.assertEquals("done", rs.getString(2));
        }
    }
}
