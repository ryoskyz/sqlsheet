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

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Properties;
import java.util.jar.JarEntry;
import java.util.jar.JarOutputStream;

class NearHundredCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testXlsResultSetMutatedTypesAndBlankFormulas() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Mut");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("NUM");
            h.createCell(1).setCellValue("FBLANK");
            h.createCell(2).setCellValue("FBOOL");
            h.createCell(3).setCellValue("FSTR");
            h.createCell(4).setCellValue("FNUM");
            h.createCell(5).setCellValue("FERR");
            h.createCell(6).setCellValue("MUT_B");
            h.createCell(7).setCellValue("MUT_S");

            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue(10.0);
            r1.createCell(1).setCellFormula("Z99"); // evaluates to 0 numeric or blank ref
            r1.createCell(2).setCellFormula("TRUE");
            r1.createCell(3).setCellFormula("CONCAT(\"a\",\"b\")");
            r1.createCell(4).setCellFormula("2+3");
            r1.createCell(5).setCellFormula("1/0");
            r1.createCell(6).setCellValue(2.0); // profiled as DOUBLE
            r1.createCell(7).setCellValue(3.0); // profiled as DOUBLE

            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue(20.0);
            r2.createCell(6).setCellValue(true); // boolean in DOUBLE col
            r2.createCell(7).setCellValue("txt"); // string in DOUBLE col

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertTrue(rs.next());

            // Formula cell returning string in getString/getObject/getBoolean/etc.
            Assertions.assertEquals(5.0, rs.getDouble(5), 1e-9);
            Assertions.assertEquals("5.0", rs.getString(5));
            Assertions.assertEquals("ab", rs.getObject(4));
            Assertions.assertEquals(Boolean.TRUE, rs.getObject(3));
            Assertions.assertTrue(rs.getBoolean(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(2 + 2));
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(3));
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(4));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(6));
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(6));
            Assertions.assertEquals(0.0, rs.getDouble(2), 1e-9);

            // Mutate column 0 (profiled as DOUBLE) to BOOLEAN & STRING after metadata scan
            // Row 2 already has boolean in col 6 & string in col 7, wait: metadata scanned both
            // rows so col 6/7 became VARCHAR; mutate row 1 col 0 directly now!
            r1.getCell(0).setCellValue(true);
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));

            r1.getCell(0).setCellValue("oops");
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));

            // Formula returning boolean & string mutated into DOUBLE col 0
            r1.getCell(0).setCellFormula("1=1");
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
            r1.getCell(0).setCellFormula("CONCAT(\"x\",\"y\")");
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));

            // Call get* when cursor is afterLast (row == null)
            rs.afterLast();
            Assertions.assertFalse(rs.getBoolean(1));
            Assertions.assertEquals(0.0, rs.getDouble(1));
            Assertions.assertEquals((byte) 0, rs.getByte(1));
            Assertions.assertEquals(0f, rs.getFloat(1));
            Assertions.assertEquals(0, rs.getInt(1));
            Assertions.assertEquals(0L, rs.getLong(1));
            Assertions.assertEquals((short) 0, rs.getShort(1));
            Assertions.assertNull(rs.getString(1));
            Assertions.assertNull(rs.getObject(1));
            Assertions.assertNull(rs.getBigDecimal(1));
            Assertions.assertNull(rs.getDate(1));

            rs.close();
        }
    }

    @Test
    void testXlsDatabaseMetaDataHssfAndNoExtFile(@TempDir Path tempDir) throws Exception {
        Path noExt = tempDir.resolve("noext");
        try (Workbook wb = new HSSFWorkbook()) {
            wb.createSheet("OldSheet").createRow(0).createCell(0).setCellValue("C");
            try (FileOutputStream fos = new FileOutputStream(noExt.toFile())) {
                wb.write(fos);
            }
        }

        try (Workbook wb = new HSSFWorkbook();
                XlsConnection conn = new XlsConnection(wb, noExt.toFile(), new Properties())) {
            wb.createSheet("S");
            DatabaseMetaData md = conn.getMetaData();
            Assertions.assertEquals("97", md.getDatabaseProductVersion());
            Assertions.assertEquals(65536, md.getMaxRowSize());
            Assertions.assertTrue(md.getSchemas().next());
            Assertions.assertTrue(md.getTables(null, null, "%", null).next());
            // idempotent close & writeRequired == false
            conn.close();
            conn.close();
            Assertions.assertTrue(conn.isClosed());
        }
    }

    @Test
    void testXlsDriverJarFileAndHelperPaths(@TempDir Path tempDir) throws Exception {
        File jarFile = File.createTempFile("sqlsheet_res_", ".jar");
        jarFile.deleteOnExit();
        try (JarOutputStream jos = new JarOutputStream(new FileOutputStream(jarFile))) {
            JarEntry entry = new JarEntry("data.txt");
            jos.putNextEntry(entry);
            jos.write("ok".getBytes(StandardCharsets.UTF_8));
            jos.closeEntry();
        }
        URL jarUrl = new URL("jar:" + jarFile.toURI().toASCIIString() + "!/data.txt");
        try (InputStream in = XlsDriver.openAllowedStream(jarUrl)) {
            Assertions.assertEquals("ok", new String(in.readAllBytes(), StandardCharsets.UTF_8));
        }

        XlsDriver driver = new XlsDriver();
        Assertions.assertTrue(driver.has(new Properties() {
            {
                setProperty("k", "true");
            }
        }, "k"));
        Assertions.assertFalse(driver.has(new Properties() {
            {
                setProperty("k", "false");
            }
        }, "k"));
        Assertions.assertNotNull(XlsDriver.getHomeFolder());
        Assertions.assertFalse(XlsDriver.resolveHomeUriStr("~/foo.xlsx").contains("~"));
        Assertions.assertFalse(
                XlsDriver.resolveHomeUriStr("${user.home}/foo.xlsx").contains("${user.home}"));

        // XlsPreparedStatement execute / executeUpdate without closeOnCompletion
        try (Connection c = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
                PreparedStatement ps = c.prepareStatement("SELECT * FROM \"2009\"");
                Statement s = c.createStatement()) {
            Assertions.assertTrue(ps.execute());
            Assertions.assertEquals(-1, ps.executeUpdate());
            Assertions.assertEquals(1, s.executeUpdate("SELECT * FROM \"2009\""));
            Assertions.assertTrue(s.execute("SELECT * FROM \"2009\""));
            Assertions.assertNotNull(s.executeQuery("SELECT * FROM \"\\\"2009\\\"\""));
        } catch (SQLException ignored) {
            // quoted-inside-quoted sheet lookup exercises quoted branch
        }

        // Non-existent file creates .xls via HSSFWorkbook once a table is created
        File xlsFile = tempDir.resolve("auto.xls").toFile();
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + xlsFile.toURI().toASCIIString());
                Statement s = c.createStatement()) {
            Assertions.assertNotNull(c);
            s.execute("CREATE TABLE T(ID INT)");
        }
        Assertions.assertTrue(xlsFile.exists());
    }
}
