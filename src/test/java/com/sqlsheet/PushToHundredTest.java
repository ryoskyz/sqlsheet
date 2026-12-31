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

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.IOException;
import java.lang.reflect.Proxy;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.SQLException;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.Properties;

class PushToHundredTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testXlsConnectionIoErrorsAndGetInt(@TempDir Path tempDir) throws Exception {
        // Writing to a directory triggers real IOException in close()
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S");
            XlsConnection conn = new XlsConnection(wb, tempDir.toFile(), new Properties());
            conn.setWriteRequired(true);
            Assertions.assertTrue(conn.getWriteRequired());
            Assertions.assertEquals(42, conn.getInt("missing", 42));
            Properties p = new Properties();
            p.setProperty("present", "7");
            Assertions.assertEquals(7, new XlsConnection(wb, null, p).getInt("present", 42));
            Assertions.assertThrows(SQLException.class, conn::close);
        }

        // Workbook.close() throwing IOException is handled safely
        Workbook failingWb = (Workbook) Proxy.newProxyInstance(
                Workbook.class.getClassLoader(),
                new Class<?>[] {Workbook.class},
                (proxy, method, args) -> {
                    if ("close".equals(method.getName())) {
                        throw new IOException("simulated close failure");
                    }
                    return null;
                });
        XlsConnection conn2 = new XlsConnection(failingWb, null, new Properties());
        conn2.close();
        Assertions.assertTrue(conn2.isClosed());
    }

    @Test
    void testXlsDatabaseMetaDataErrorAndQuotedSheet() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("MetaErr");
            s.createRow(0).createCell(0).setCellValue("E");
            s.createRow(1).createCell(0).setCellErrorValue((byte) 7);
            try (XlsConnection conn = new XlsConnection(wb, null, new Properties())) {
                Assertions.assertThrows(RuntimeException.class,
                        () -> conn.getMetaData().getColumns(null, null, "MetaErr", "%"));
            }
        }

        // XlsResultSetMetaData formula returning numeric vs string
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("FMeta");
            s.createRow(0).createCell(0).setCellValue("F1");
            s.createRow(1).createCell(0).setCellFormula("1+2");
            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertEquals(java.sql.Types.DOUBLE, rs.getMetaData().getColumnType(1));
            rs.close();
        }

        // XlsResultSet cursor & update edge cases
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Edge");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("C1");
            h.createCell(1).setCellValue("C2");
            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue(1.0);
            r1.createCell(1).setCellValue(Date.valueOf(LocalDate.of(2026, 2, 2)));
            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.next());
            Assertions.assertNotNull(rs.getDate(2, java.util.Calendar.getInstance()));
            Assertions.assertNotNull(rs.getBigDecimal(1, 2));
            rs.updateDouble(1, 5.0);
            rs.updateNull(2);
            rs.moveToInsertRow(); // skips row 1 because cell 0 exists
            rs.updateDouble(1, 9.0);
            rs.close();
        }

        // XlsStatement quoted sheet & executeUpdate false closeOnCompletion
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:ram:///push_hundred_" + System.nanoTime() + ".xlsx");
                Statement s = c.createStatement()) {
            Assertions.assertEquals(1, s.executeUpdate("CREATE TABLE QUOTED_T (A INT)"));
            Assertions.assertTrue(s.execute("DROP TABLE QUOTED_T"));
            Assertions.assertEquals(1, s.executeUpdate("CREATE TABLE \"2009\" (A INT)"));
            Assertions.assertEquals("2009",
                    XlsStatement.getSheetNamed(
                            ((XlsConnection) c).getWorkBook(), "\"2009\"").getSheetName());
        }
    }
}
