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
import java.net.URL;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.SQLException;
import java.sql.Statement;

class DeepCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testXlsResultSetBooleanAndStringObjectsAndNullUpdaters() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Deep");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("B");
            h.createCell(1).setCellValue("S");
            h.createCell(2).setCellValue("N");
            Row r = s.createRow(1);
            r.createCell(0).setCellValue(true);
            r.createCell(1).setCellValue("ok");
            r.createCell(2).setCellValue(3.5);
            // Make col 0 VARCHAR so getObject/getString return boolean
            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue("mix");

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(Boolean.TRUE, rs.getObject(1));
            Assertions.assertEquals("true", rs.getString(1));
            Assertions.assertEquals("ok", rs.getObject(2));
            Assertions.assertEquals("ok", rs.getString(2));
            Assertions.assertEquals(3.5, rs.getObject(3));

            // Null-cell updates exercise the false branch of cell != null helpers
            rs.afterLast();
            rs.updateBoolean(1, false);
            rs.updateByte(3, (byte) 1);
            rs.updateDouble(3, 1.0);
            rs.updateFloat(3, 1.0f);
            rs.updateInt(3, 1);
            rs.updateLong(3, 1L);
            rs.updateNull(1);
            rs.close();
        }
    }

    @Test
    void testXlsDriverOpaqueNullByteAndClasspathEdgeCases(@TempDir Path tempDir) throws Exception {
        XlsDriver driver = new XlsDriver();

        // Raw null byte in URL
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:file:///tmp/a\u0000b.xlsx", null));
        // Empty classpath path
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:", null));
        // Null byte in classpath path
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:/a%00b.xlsx", null));
        // Null byte in file path
        Assertions.assertThrows(IOException.class,
                () -> XlsDriver.toSafeFile(new URL("file:///tmp/a\u0000b.xlsx")));
        // Opaque file URI with relative path
        Path target = tempDir.resolve("opaque.xlsx");
        try (Connection c = driver.connect("jdbc:xls:file:" + target.toString(), null);
                Statement s = c.createStatement()) {
            Assertions.assertNotNull(s);
            s.execute("CREATE TABLE T(ID INT)");
        }
        Assertions.assertTrue(target.toFile().exists());
    }
}
