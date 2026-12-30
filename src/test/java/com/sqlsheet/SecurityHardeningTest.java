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

import com.sqlsheet.util.SafeXml;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamReader;
import java.io.IOException;
import java.io.StringReader;
import java.net.URL;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;

class SecurityHardeningTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testSafeXmlDisablesDtdAndExternalEntities() {
        XMLInputFactory factory = SafeXml.createSafeInputFactory();
        Assertions.assertEquals(Boolean.FALSE, factory.getProperty(XMLInputFactory.SUPPORT_DTD));
        Assertions.assertEquals(Boolean.FALSE,
                factory.getProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES));
        Assertions.assertEquals(Boolean.FALSE,
                factory.getProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES));

        String xxe = "<!DOCTYPE foo [<!ENTITY xxe SYSTEM \"file:///etc/passwd\">]><root>&xxe;</root>";
        StringBuilder collected = new StringBuilder();
        Assertions.assertDoesNotThrow(() -> {
            XMLStreamReader reader = factory.createXMLStreamReader(new StringReader(xxe));
            try {
                while (reader.hasNext()) {
                    int event = reader.next();
                    if (event == XMLStreamReader.CHARACTERS) {
                        collected.append(reader.getText());
                    }
                }
            } finally {
                reader.close();
            }
        });
        Assertions.assertFalse(collected.toString().contains("root:"),
                "External entity must not be expanded");
    }

    @Test
    void testDriverRejectsDisallowedSchemesAndTraversal() {
        XlsDriver driver = new XlsDriver();

        Assertions.assertThrows(IllegalArgumentException.class, () -> driver.connect(null, null));
        Assertions.assertDoesNotThrow(() -> Assertions.assertNull(driver.connect("jdbc:h2:mem:", null)));
        Assertions.assertFalse(driver.acceptsURL(null));
        Assertions.assertTrue(driver.acceptsURL("jdbc:xls:file:///tmp/a.xlsx"));
        Assertions.assertEquals(0, driver.getPropertyInfo("jdbc:xls:file:a.xlsx", null).length);
        Assertions.assertTrue(driver.jdbcCompliant());
        Assertions.assertEquals(XlsDriver.DRIVER_MAJOR_VERSION, driver.getMajorVersion());
        Assertions.assertEquals(XlsDriver.DRIVER_MINOR_VERSION, driver.getMinorVersion());
        Assertions.assertTrue(driver.getMajorVersion() > 0);
        Assertions.assertTrue(XlsDriver.DRIVER_VERSION.startsWith(
                driver.getMajorVersion() + "." + driver.getMinorVersion()));
        Assertions.assertEquals("9.8.7", XlsDriver.loadDriverVersion(" 9.8.7 ", "missing.properties"));
        Assertions.assertEquals("0.0.0", XlsDriver.loadDriverVersion(" ", "missing.properties"));
        Assertions.assertEquals(7, XlsDriver.parseVersionPart("7.2.1-fork.1", 0));
        Assertions.assertEquals(2, XlsDriver.parseVersionPart("7.2-rc1", 1));
        Assertions.assertEquals(0, XlsDriver.parseVersionPart("7", 1));
        Assertions.assertEquals(0, XlsDriver.parseVersionPart("abc.def", 0));
        Assertions.assertEquals(0, XlsDriver.parseVersionPart("7.2", -1));
        SQLFeatureNotSupportedException parentLoggerEx =
                Assertions.assertThrows(SQLFeatureNotSupportedException.class, driver::getParentLogger);
        Assertions.assertEquals(XlsDriver.NOT_SUPPORTED_MESSAGE, parentLoggerEx.getMessage());

        // SSRF prevention
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:http://example.com/evil.xlsx", null));
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:https://example.com/evil.xlsx", null));
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:ftp://example.com/evil.xlsx", null));

        // Classpath traversal & missing slash
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:/../META-INF/MANIFEST.MF", null));
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:relative.xlsx", null));
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:/does_not_exist.xlsx", null));

        // Null byte
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:file:///tmp/a%00.xlsx", null));

        // Invalid query param
        Assertions.assertThrows(SQLException.class,
                () -> driver.connect("jdbc:xls:classpath:/test.xlsx?=bad", null));

        // openAllowedStream rejects http and jar:http
        Assertions.assertThrows(IOException.class, () -> XlsDriver.openAllowedStream(null));
        Assertions.assertThrows(IOException.class,
                () -> XlsDriver.openAllowedStream(new URL("http://example.com/a.xlsx")));
        Assertions.assertThrows(IOException.class,
                () -> XlsDriver.openAllowedStream(new URL("jar:http://example.com/a.jar!/a.xlsx")));
        Assertions.assertThrows(IOException.class,
                () -> XlsDriver.toSafeFile(new URL("http://example.com/a.xlsx")));
    }

    @Test
    void testDriverConnectWithNullPropertiesAndQueryParsing() throws Exception {
        XlsDriver driver = new XlsDriver();
        try (Connection conn = driver.connect(
                "jdbc:xls:classpath:/test.xlsx?custom=a=b&flagOnly&&", null)) {
            Assertions.assertNotNull(conn);
            Assertions.assertFalse(conn.isClosed());
        }
    }

    @Test
    void testPreparedStatementNullAndCharacterStreamValidation() throws Exception {
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:ram:///sec_tbl_" + System.nanoTime() + ".xlsx");
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE SEC_TBL (C1 VARCHAR(50), C2 VARCHAR(50))");
            try (PreparedStatement ps = conn.prepareStatement(
                    "INSERT INTO SEC_TBL (C1, C2) VALUES (?, ?)")) {
                Assertions.assertThrows(SQLException.class, () -> ps.setString(0, "bad"));
                Assertions.assertThrows(SQLException.class,
                        () -> ps.setCharacterStream(1, new StringReader("abc"), -1));
                Assertions.assertThrows(SQLException.class,
                        () -> ps.setCharacterStream(1, new StringReader("abc"), 50_000_000));
                Assertions.assertThrows(SQLException.class,
                        () -> ps.setCharacterStream(1, new StringReader("ab"), 5));
                // missing params
                Assertions.assertThrows(SQLException.class, ps::execute);

                ps.setCharacterStream(1, new StringReader("hello"), 5);
                ps.setNull(2, Types.VARCHAR);
                ps.execute();

                ps.clearParameters();
                ps.setCharacterStream(1, null, 0);
                ps.setNull(2, Types.VARCHAR, "VARCHAR");
                ps.execute();
            }

            try (ResultSet rs = stmt.executeQuery("SELECT * FROM SEC_TBL")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("hello", rs.getString(1));
                Assertions.assertNull(rs.getString(2));
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getString(1));
                Assertions.assertNull(rs.getString(2));
            }
        }
    }

    @Test
    void testStatementSheetIndexBoundsAndDropMissingTable() throws Exception {
        Assertions.assertFalse(XlsStatement.SHEET_INDEX_PATTERN.matcher("my_sheet[0]").matches());
        Assertions.assertTrue(XlsStatement.SHEET_INDEX_PATTERN.matcher("sheet[0]").matches());

        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("DataSheet");
            Assertions.assertEquals("DataSheet",
                    XlsStatement.getSheetNamed(wb, "sheet[0]").getSheetName());
            Assertions.assertThrows(SQLException.class,
                    () -> XlsStatement.getSheetNamed(wb, "sheet[99]"));
        }

        try (Connection conn = DriverManager.getConnection("jdbc:xls:classpath:/test.xlsx");
                Statement stmt = conn.createStatement()) {
            Assertions.assertThrows(SQLException.class, () -> stmt.execute("DROP TABLE NO_SUCH_SHEET"));
        }
    }

    @Test
    void testResultSetMetaDataDuplicateNamesAndEmptySheet() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Dup");
            Row header = s.createRow(0);
            header.createCell(0).setCellValue("A");
            header.createCell(1).setCellValue("A");
            header.createCell(2).setCellValue("A");

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            Assertions.assertEquals("A", rs.getMetaData().getColumnName(1));
            Assertions.assertEquals("A_1", rs.getMetaData().getColumnName(2));
            Assertions.assertEquals("A_2", rs.getMetaData().getColumnName(3));
            Assertions.assertEquals(Types.VARCHAR, rs.getMetaData().getColumnType(1));
            Assertions.assertEquals("java.lang.String", rs.getMetaData().getColumnClassName(1));
            Assertions.assertEquals("VARCHAR", rs.getMetaData().getColumnTypeName(1));
            rs.close();
        }
    }

    @Test
    void testPoiZipSecureFileDefaultsAreActive() {
        double minInflateRatio = ZipSecureFile.getMinInflateRatio();
        Assertions.assertTrue(minInflateRatio > 0.0 && minInflateRatio < 1.0,
                "Expected positive zip-bomb inflate ratio limit, got: " + minInflateRatio);
        Assertions.assertTrue(ZipSecureFile.getMaxEntrySize() > 0L);
        Assertions.assertTrue(ZipSecureFile.getMaxTextSize() > 0L);
    }

    @Test
    void testDeprecatedDriverAliasesInstantiate() {
        Assertions.assertInstanceOf(XlsDriver.class, new com.googlecode.sqlsheet.Driver());
        Assertions.assertInstanceOf(XlsDriver.class, new net.pcal.sqlsheet.XlsDriver());
    }
}
