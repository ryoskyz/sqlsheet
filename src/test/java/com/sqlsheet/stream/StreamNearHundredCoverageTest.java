/*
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
package com.sqlsheet.stream;

import org.apache.poi.hssf.record.NumberRecord;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.eventusermodel.ReadOnlySharedStringsTable;
import org.apache.poi.xssf.eventusermodel.XSSFReader;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.xml.namespace.QName;
import javax.xml.stream.XMLEventFactory;
import javax.xml.stream.events.Attribute;
import java.io.FileOutputStream;
import java.io.StringReader;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Properties;

class StreamNearHundredCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testStreamResultSetTypeMismatchAndClose(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("mismatch.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Mix");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("D");
            h.createCell(1).setCellValue("D"); // duplicate header
            h.createCell(2).setCellValue("BOOL");
            h.createCell(3).setCellValue("DT");
            h.createCell(4).setCellValue("BL");
            h.createCell(5).setCellValue("");  // empty header at end

            CellStyle ds = wb.createCellStyle();
            ds.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            // Row 1 is profiled by XlsStreamingResultSetMetaData: col 0 = DOUBLE
            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue(1.0);
            r1.createCell(1).setCellValue(2.0);
            r1.createCell(2).setCellValue(true);
            Cell dc = r1.createCell(3);
            dc.setCellValue(Date.valueOf(LocalDate.of(2026, 7, 1)));
            dc.setCellStyle(ds);
            r1.createCell(4).setBlank();
            r1.createCell(5).setCellValue("skip");

            // Row 2 puts BOOLEAN and STRING into DOUBLE col 0!
            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue(true);
            r2.createCell(1).setCellValue("str");
            Row r3 = s.createRow(3);
            r3.createCell(0).setCellValue("bad");
            Row r4 = s.createRow(4);
            r4.createCell(0).setCellFormula("1+2");

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Mix")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertTrue(rs.getBoolean("BOOL"));
            Assertions.assertEquals("true", rs.getString("BOOL"));
            Assertions.assertNull(rs.getObject("BL"));
            Assertions.assertNull(rs.getString("BL"));

            // Row 2: boolean in DOUBLE col 0, string in DOUBLE col 1
            Assertions.assertTrue(rs.next());
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(2));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(2));

            // Row 3: string in DOUBLE col 0
            Assertions.assertTrue(rs.next());
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));

            // Row 4: formula cell
            Assertions.assertTrue(rs.next());
            Assertions.assertNull(rs.getObject(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
        }

        // XlsStreamConnection idempotent close & null info
        try (XlsStreamConnection sc = new XlsStreamConnection(xlsx.toUri().toURL(), null)) {
            Assertions.assertEquals(1, sc.getInt("headLine", 1));
            sc.close();
            sc.close();
            Assertions.assertTrue(sc.isClosed());
        }

        // XlsStreamPreparedStatement executeUpdate with closeOnCompletion & EOF reader
        try (XlsStreamConnection sc = new XlsStreamConnection(xlsx.toUri().toURL(), new Properties());
                XlsStreamPreparedStatement ps =
                        new XlsStreamPreparedStatement(sc, "SELECT * FROM Mix", 1, 0)) {
            Assertions.assertThrows(SQLException.class,
                    () -> ps.setCharacterStream(1, new StringReader("a"), 5));
            ps.closeOnCompletion();
            Assertions.assertEquals(-1, ps.executeUpdate());
        }
    }

    @Test
    void testAbstractAndXlsSheetIteratorRemainingPaths(@TempDir Path tempDir) throws Exception {
        Path xls = tempDir.resolve("iter.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            Sheet s = wb.createSheet("S");
            s.createRow(0).createCell(0).setCellValue("H");
            s.createRow(1).createCell(0).setCellValue(12.0);
            try (FileOutputStream fos = new FileOutputStream(xls.toFile())) {
                wb.write(fos);
            }
        }

        XlsSheetIterator it = new XlsSheetIterator(xls.toUri().toURL(), "S");
        Map<Long, List<AbstractXlsSheetIterator.CellValueHolder>> rows = new HashMap<>();
        AbstractXlsSheetIterator.CellValueHolder h = new AbstractXlsSheetIterator.CellValueHolder();
        h.stringValue = "val";
        rows.put(0L, List.of(h));
        rows.put(1L, List.of(h));
        it.setRowValues(rows);
        Assertions.assertEquals("val", it.getCurrentRowValue(0).stringValue);
        Assertions.assertEquals("val", it.getNextRowValue(0).stringValue);
        Assertions.assertNull(it.getCurrentRowValue(5).stringValue);
        Assertions.assertNull(it.getNextRowValue(5).stringValue);
        Assertions.assertNull(it.convertDateValue(1.0, 0, "General"));

        NumberRecord nr = new NumberRecord();
        nr.setValue(9.5);
        it.processRecord(nr);
        it.onClose();
        it.onClose();
    }

    @Test
    void testXlsxEventHandlerNumberWithStyle(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("styled.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("S1");
            CellStyle cs = wb.createCellStyle();
            cs.setDataFormat(wb.createDataFormat().getFormat("0.00"));
            Cell c = s.createRow(0).createCell(0);
            c.setCellValue(1.5);
            c.setCellStyle(cs);
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        XlsxSheetIterator xit = new XlsxSheetIterator(xlsx.toUri().toURL(), "S1");
        try (OPCPackage pkg = OPCPackage.open(xlsx.toFile(), PackageAccess.READ)) {
            XSSFReader reader = new XSSFReader(pkg);
            StylesTable styles = reader.getStylesTable();
            ReadOnlySharedStringsTable sst = new ReadOnlySharedStringsTable(pkg);
            XlsxSheetIterator.XSSFSheetEventHandler handler =
                    xit.new XSSFSheetEventHandler(styles, sst);
            XMLEventFactory ef = XMLEventFactory.newInstance();
            // NUMBER cell with style index 1
            List<Attribute> attrs = List.of(
                    ef.createAttribute(new QName("r"), "B1"),
                    ef.createAttribute(new QName("s"), "1"));
            handler.startElement(ef.createStartElement(new QName("c"), attrs.iterator(), null));
            handler.startElement(ef.createStartElement(new QName("v"),
                    Collections.emptyIterator(), null));
            handler.characters("1.5".toCharArray());
            handler.endElement(ef.createEndElement(new QName("v"), null));
            // NUMBER cell without style (formatString == null)
            List<Attribute> plainAttrs = List.of(ef.createAttribute(new QName("r"), "C1"));
            handler.startElement(ef.createStartElement(new QName("c"), plainAttrs.iterator(), null));
            handler.startElement(ef.createStartElement(new QName("v"),
                    Collections.emptyIterator(), null));
            handler.characters("2.5".toCharArray());
            handler.endElement(ef.createEndElement(new QName("v"), null));
        } finally {
            xit.onClose();
        }
        Assertions.assertNotNull(xit.getColumns());
    }
}
