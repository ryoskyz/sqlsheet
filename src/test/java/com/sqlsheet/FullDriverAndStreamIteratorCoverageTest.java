/*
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
import com.sqlsheet.stream.XlsSheetIterator;
import com.sqlsheet.util.SafeXml;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.SQLException;
import java.sql.Statement;

class FullDriverAndStreamIteratorCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testDriverFileCreationAndWriteStreaming(@TempDir Path tempDir) throws Exception {
        Path newXls = tempDir.resolve("brand_new.xls");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + newXls.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (A INT)");
        }
        Assertions.assertTrue(newXls.toFile().exists());

        Path newXlsx = tempDir.resolve("stream_new.xlsx");
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:" + newXlsx.toUri().toASCIIString() + "?writeStreaming=true");
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (A INT)");
        }
        Assertions.assertTrue(newXlsx.toFile().exists());

        // Re-open non-empty with writeStreaming=true (logs warning path)
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:" + newXlsx.toUri().toASCIIString() + "?writeStreaming=true")) {
            Assertions.assertNotNull(c);
        }

        // Opaque Windows file: URI
        try (Connection c = DriverManager.getConnection("jdbc:xls:file:" + newXls.toString())) {
            Assertions.assertNotNull(c);
        }

        // Invalid URI / missing scheme
        Assertions.assertThrows(SQLException.class,
                () -> DriverManager.getConnection("jdbc:xls:not_a_uri_scheme"));
        Assertions.assertThrows(SQLException.class,
                () -> DriverManager.getConnection("jdbc:xls:file://bad host with spaces"));
    }

    @Test
    void testParserDateTimeAndSelectInto() throws Exception {
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertDoesNotThrow(() -> parser.parse(
                "INSERT INTO T (A, B, C) VALUES ({d '2026-01-01'}, {ts '2026-01-01 12:00:00'}, {t '12:00:00'})"));
        com.sqlsheet.parser.SelectStarStatement intoStmt =
                (com.sqlsheet.parser.SelectStarStatement) parser.parse("SELECT * INTO NEW_T FROM T");
        Assertions.assertEquals("NEW_T", intoStmt.getIntoTable());
    }

    @Test
    void testSafeXmlOutputFactory() {
        Assertions.assertNotNull(SafeXml.createOutputFactory());
    }

    @Test
    void testXlsSheetIteratorExtraRecordTypes(@TempDir Path tempDir) throws Exception {
        Path xls = tempDir.resolve("records.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            Sheet s = wb.createSheet("Recs");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("S");
            h.createCell(1).setCellValue("N");
            h.createCell(2).setCellValue("B");
            h.createCell(3).setCellValue("FNUM");
            h.createCell(4).setCellValue("FSTR");
            h.createCell(5).setCellValue("BL");

            Row r = s.createRow(1);
            r.createCell(0).setCellValue("hello");
            r.createCell(1).setCellValue(42.0);
            r.createCell(2).setCellValue(true);
            r.createCell(3).setCellFormula("B2*2");
            r.createCell(4).setCellFormula("CONCAT(\"a\",\"b\")");
            r.createCell(5).setBlank();

            try (FileOutputStream fos = new FileOutputStream(xls.toFile())) {
                wb.write(fos);
            }
        }

        XlsSheetIterator it = new XlsSheetIterator(xls.toUri().toURL(), "Recs");
        Assertions.assertTrue(it.hasNext());
        Assertions.assertNotNull(it.next());
        it.remove();
        Assertions.assertTrue(it.getLastRowNumber() >= 0);
        Assertions.assertTrue(it.getLastColumnNumber() >= -1);
    }
}
