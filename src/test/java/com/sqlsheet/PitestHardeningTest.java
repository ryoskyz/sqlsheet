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

import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
import com.sqlsheet.stream.StreamingRowResultSet;
import com.sqlsheet.stream.StreamingRowSource;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Timestamp;
import java.util.Iterator;
import java.util.List;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Targeted tests covering previously uncovered branches and mutation hotspots.
 */
class PitestHardeningTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testStreamingRowResultSetTimestampsAndCloseOnCompletion() throws Exception {
        Date d = Date.valueOf("2026-06-15");
        Timestamp ts = Timestamp.valueOf("2026-06-15 12:34:56");
        List<Object[]> rows = List.of(
                new Object[] {"TS", "D", "TXT"},
                new Object[] {ts, d, "abc"},
                new Object[] {null, null, null});
        StreamingRowSource source = new StreamingRowSource() {
            @Override
            public List<String> getSheetNames() {
                return List.of("S1", "!HIDDEN");
            }

            @Override
            public Iterator<Object[]> openSheet(String sheetName) {
                return rows.iterator();
            }

            @Override
            public void close() {
                // no-op
            }
        };

        try (StreamingRowResultSet rs = new StreamingRowResultSet(source, "S1", 1, 0)) {
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(ts, rs.getTimestamp(1));
            Assertions.assertEquals(new Timestamp(d.getTime()), rs.getTimestamp(2));
            Assertions.assertNull(rs.getTimestamp(3));
            Assertions.assertTrue(rs.next());
            Assertions.assertNull(rs.getTimestamp(1));
            Assertions.assertNull(rs.getTimestamp(2));
            rs.close();
            // Second close is idempotent
            rs.close();
        }

        // Verify closeOnCompletion closes attached Statement
        Path odsPath = tempDir.resolve("close_on_comp.ods");
        String odsUrl = "jdbc:ods:" + odsPath.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(odsUrl);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(20))");
            s.execute("INSERT INTO T VALUES (1, 'a')");
        }
        try (Connection c = DriverManager.getConnection(odsUrl + "?readStreaming=true")) {
            Statement s = c.createStatement();
            Assertions.assertInstanceOf(
                    SQLFeatureNotSupportedException.class, ((AbstractXlsStatement) s).nyi());
            s.closeOnCompletion();
            ResultSet rs = s.executeQuery("SELECT * FROM T");
            Assertions.assertTrue(rs.next());
            rs.close();
            Assertions.assertTrue(s.isClosed());

            // Streaming metadata getTables filters (schemaPattern, tableNamePattern, types)
            DatabaseMetaData md = c.getMetaData();
            try (ResultSet tables = md.getTables(null, "close_on_comp", "T%", new String[] {"TABLE"})) {
                Assertions.assertTrue(tables.next());
                Assertions.assertEquals("T", tables.getString("TABLE_NAME"));
                Assertions.assertFalse(tables.next());
            }
            try (ResultSet tables = md.getTables(null, "nope", "%", new String[] {"TABLE"})) {
                Assertions.assertFalse(tables.next());
            }
            try (ResultSet tables = md.getTables(null, null, "%", new String[] {"VIEW"})) {
                Assertions.assertFalse(tables.next());
            }
        }
    }

    @Test
    void testBooleanFormulaStringAndStatementNyi() throws Exception {
        Path xlsx = tempDir.resolve("bool_formula.xlsx");
        try (Workbook wb = new XSSFWorkbook();
                FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
            Sheet sheet = wb.createSheet("T");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("FLAG");
            header.createCell(1).setCellValue("NUM_AS_STR");
            Row row1 = sheet.createRow(1);
            row1.createCell(0).setCellValue("text");
            row1.createCell(1).setCellValue(10);
            Row row2 = sheet.createRow(2);
            row2.createCell(0).setCellFormula("1=1");
            row2.createCell(1).setCellFormula("2=3");
            wb.write(fos);
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM T")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.next());
            // Column 1 is VARCHAR (row1='text'), formula evaluates to BOOLEAN -> "true"
            Assertions.assertEquals("true", rs.getString(1));
            Assertions.assertTrue(rs.getBoolean(1));
            // Column 2 is NUMERIC/DOUBLE (row1=10), boolean formula asString throws mismatch
            Assertions.assertThrows(SQLException.class, () -> rs.getString(2));
        }

        // Direct parser count getters and AbstractXlsStatement.nyi()
        SqlSheetParser parser = new SqlSheetParser();
        SelectStarStatement plain = (SelectStarStatement) parser.parse("SELECT * FROM T");
        Assertions.assertNull(plain.getCountExpr());
        Assertions.assertEquals("COUNT(*)", plain.getCountLabel());
        SelectStarStatement cnt = (SelectStarStatement) parser.parse("SELECT COUNT(A) AS C FROM T");
        Assertions.assertNotNull(cnt.getCountExpr());
        Assertions.assertEquals("C", cnt.getCountLabel());
    }
}
