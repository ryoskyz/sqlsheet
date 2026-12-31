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
package com.sqlsheet.ods;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.zip.CRC32;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Unit tests for LibreOffice Calc ({@code .ods}) codec and JDBC integration. */
class OdsCodecTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static int findCentralDirOffset(byte[] zipBytes) {
        for (int i = 0; i <= zipBytes.length - 4; i++) {
            if (zipBytes[i] == 0x50 && zipBytes[i + 1] == 0x4b
                    && zipBytes[i + 2] == 0x01 && zipBytes[i + 3] == 0x02) {
                return i;
            }
        }
        throw new IllegalStateException("Central directory header not found");
    }

    private static byte[] buildZip(Object[]... entries) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(out, StandardCharsets.UTF_8)) {
            for (Object[] e : entries) {
                String name = (String) e[0];
                byte[] data = ((String) e[1]).getBytes(StandardCharsets.UTF_8);
                boolean stored = e.length > 2 && Boolean.TRUE.equals(e[2]);
                ZipEntry ze = new ZipEntry(name);
                if (stored) {
                    ze.setMethod(ZipEntry.STORED);
                    ze.setSize(data.length);
                    ze.setCompressedSize(data.length);
                    CRC32 crc = new CRC32();
                    crc.update(data);
                    ze.setCrc(crc.getValue());
                }
                zip.putNextEntry(ze);
                zip.write(data);
                zip.closeEntry();
            }
        }
        return out.toByteArray();
    }

    @Test
    void testIsOdsFileName() {
        Assertions.assertTrue(OdsCodec.isOdsFileName("report.ods"));
        Assertions.assertTrue(OdsCodec.isOdsFileName("REPORT.ODS"));
        Assertions.assertFalse(OdsCodec.isOdsFileName("report.xlsx"));
        Assertions.assertFalse(OdsCodec.isOdsFileName(null));
    }

    @Test
    void testWriteProducesOdfCompliantArchive() throws IOException {
        byte[] bytes;
        try (Workbook wb = OdsCodec.createEmptyWorkbook()) {
            Sheet sheet = wb.createSheet("Data");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("NAME");
            header.createCell(2).setCellValue("ACTIVE");
            header.createCell(3).setCellValue("CREATED");
            header.createCell(4).setCellValue("CALC");
            header.createCell(5).setCellValue("BOOL_F");
            header.createCell(6).setCellValue("STR_F");
            header.createCell(7).setCellValue("DATE_F");

            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r1 = sheet.createRow(1);
            r1.createCell(0).setCellValue(42.5);
            r1.createCell(1).setCellValue("Line1\n<tag & \"quote\">");
            r1.createCell(2).setCellValue(true);
            Cell d1 = r1.createCell(3);
            d1.setCellValue(LocalDate.of(2025, 6, 15).atStartOfDay());
            d1.setCellStyle(dateStyle);
            r1.createCell(4).setCellFormula("A2+10");
            r1.createCell(5).setCellFormula("TRUE");
            r1.createCell(6).setCellFormula("\"hi\"");
            Cell df = r1.createCell(7);
            df.setCellFormula("DATE(2025,6,15)");
            df.setCellStyle(dateStyle);

            // sparse gap row, blank cell gaps, extra sheet
            Row r4 = sheet.createRow(4);
            r4.createCell(2).setCellValue("Sparse");
            r4.createCell(5).setBlank();
            r4.createCell(6).setCellValue("After");
            wb.createSheet("Second");

            ByteArrayOutputStream out = new ByteArrayOutputStream();
            OdsCodec.writeFromWorkbook(wb, out);
            bytes = out.toByteArray();
        }

        // Verify 'mimetype' is first entry and stored uncompressed (ODF 1.2 requirement),
        // and verify META-INF/manifest.xml, styles.xml, and content.xml contents
        java.util.Map<String, String> entries = new java.util.HashMap<>();
        try (ZipInputStream zip = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            ZipEntry first = zip.getNextEntry();
            Assertions.assertNotNull(first);
            Assertions.assertEquals("mimetype", first.getName());
            Assertions.assertEquals(ZipEntry.STORED, first.getMethod());
            String mime = new String(zip.readAllBytes(), StandardCharsets.UTF_8);
            Assertions.assertEquals(OdsCodec.ODS_MIME_TYPE, mime);
            entries.put("mimetype", mime);
            ZipEntry next;
            while ((next = zip.getNextEntry()) != null) {
                entries.put(
                        next.getName(), new String(zip.readAllBytes(), StandardCharsets.UTF_8));
            }
        }
        Assertions.assertEquals(
                java.util.Set.of("mimetype", "META-INF/manifest.xml", "styles.xml", "content.xml"),
                entries.keySet());

        String manifest = entries.get("META-INF/manifest.xml");
        Assertions.assertTrue(manifest.startsWith("<?xml version=\"1.0\""));
        Assertions.assertTrue(manifest.contains("xmlns:manifest="));
        Assertions.assertTrue(manifest.contains("manifest:version=\"1.2\""));
        Assertions.assertTrue(
                manifest.contains("manifest:full-path=\"/\" manifest:media-type=\""
                        + OdsCodec.ODS_MIME_TYPE + "\""));
        Assertions.assertTrue(
                manifest.contains("manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\""));
        Assertions.assertTrue(
                manifest.contains("manifest:full-path=\"styles.xml\" manifest:media-type=\"text/xml\""));
        Assertions.assertTrue(manifest.endsWith("</manifest:manifest>"));

        String styles = entries.get("styles.xml");
        Assertions.assertTrue(styles.startsWith("<?xml version=\"1.0\""));
        Assertions.assertTrue(styles.contains("xmlns:office="));
        Assertions.assertTrue(styles.contains("office:version=\"1.2\""));
        Assertions.assertTrue(styles.contains("<office:styles"));
        Assertions.assertTrue(styles.endsWith("</office:document-styles>"));

        String content = entries.get("content.xml");
        Assertions.assertTrue(content.startsWith("<?xml version=\"1.0\""));
        Assertions.assertTrue(content.contains("office:version=\"1.2\""));
        Assertions.assertTrue(content.contains("number:date-style style:name=\"N100\""));
        Assertions.assertTrue(content.contains("<number:year number:style=\"long\""));
        Assertions.assertTrue(content.contains("<number:text>-</number:text>"));
        Assertions.assertTrue(content.contains("<number:month number:style=\"long\""));
        Assertions.assertTrue(content.contains("<number:day number:style=\"long\""));
        Assertions.assertTrue(content.contains("number:boolean-style style:name=\"N101\""));
        Assertions.assertTrue(content.contains("<number:boolean"));
        Assertions.assertTrue(
                content.contains("style:name=\"ce_date\" style:family=\"table-cell\" style:data-style-name=\"N100\""));
        Assertions.assertTrue(
                content.contains("style:name=\"ce_bool\" style:family=\"table-cell\" style:data-style-name=\"N101\""));
        Assertions.assertTrue(content.contains(
                "office:value-type=\"float\" office:value=\"42.5\" calcext:value-type=\"float\"><text:p>42.5</text:p>"));
        Assertions.assertTrue(content.contains(
                "office:value-type=\"boolean\" office:boolean-value=\"true\" calcext:value-type=\"boolean\"><text:p>TRUE</text:p>"));
        Assertions.assertTrue(content.contains(
                "office:value-type=\"date\" office:date-value=\"2025-06-15\" calcext:value-type=\"date\"><text:p>2025-06-15</text:p>"));
        Assertions.assertTrue(
                content.contains("office:value-type=\"string\" calcext:value-type=\"string\"><text:p>Line1</text:p>"));
        Assertions.assertTrue(content.contains("table:number-rows-repeated=\"2\""));
        Assertions.assertTrue(content.contains("table:number-columns-repeated=\"2\""));
        Assertions.assertTrue(content.contains("table:number-columns-repeated=\"3\""));
        Assertions.assertTrue(content.contains("<table:table table:name=\"Second\"></table:table>"));
        Assertions.assertTrue(content.endsWith("</office:document-content>"));

        // Verify round-trip values
        try (Workbook readBack = OdsCodec.readToWorkbook(new ByteArrayInputStream(bytes))) {
            Assertions.assertEquals(2, readBack.getNumberOfSheets());
            Sheet s = readBack.getSheet("Data");
            Assertions.assertNotNull(s);
            Row r1 = s.getRow(1);
            Assertions.assertEquals(42.5, r1.getCell(0).getNumericCellValue(), 1e-9);
            Assertions.assertEquals("Line1\n<tag & \"quote\">", r1.getCell(1).getStringCellValue());
            Assertions.assertTrue(r1.getCell(2).getBooleanCellValue());
            Assertions.assertTrue(DateUtil.isCellDateFormatted(r1.getCell(3)));
            Assertions.assertEquals(52.5, r1.getCell(4).getNumericCellValue(), 1e-9);
            Assertions.assertTrue(r1.getCell(5).getBooleanCellValue());
            Assertions.assertEquals("hi", r1.getCell(6).getStringCellValue());
            Assertions.assertTrue(DateUtil.isCellDateFormatted(r1.getCell(7)));
            Assertions.assertEquals("Sparse", s.getRow(4).getCell(2).getStringCellValue());
            Assertions.assertEquals("After", s.getRow(4).getCell(6).getStringCellValue());
        }
    }

    @Test
    void testReadLibreOfficeRepeatedCellsRowsAndTextElements() throws IOException {
        String contentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\""
                + " office:version=\"1.2\">"
                + "<office:body><office:spreadsheet>"
                + "<table:table table:name=\"LibreSheet\">"
                + "<table:table-row>"
                + "<table:table-cell office:value-type=\"string\"><text:p>A<text:s text:c=\"2\"/>B<text:tab/>C<text:line-break/>D</text:p><text:p>E</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"float\" office:value=\"12.5\" table:number-columns-repeated=\"2\"><text:p>12.5</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"boolean\" office:boolean-value=\"true\"><text:p>TRUE</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"2026-01-20T09:30:00\"><text:p>2026-01-20</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"-P1DT12H30M00S\"><text:p>-36:30</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"currency\" office:value=\"99.95\"><text:p>$99.95</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"percentage\" office:value=\"0.25\"><text:p>25%</text:p></table:table-cell>"
                + "<table:table-cell table:formula=\"of:=[.B1]+[.C1]\"/>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"bad-date\"><text:p>fallback</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"bad-time\"><text:p>tfall</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"float\" office:value=\"NaN_bad\"><text:p>nfall</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"\"><text:p>dempty</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"\"><text:p>tempty</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT1HT2M\"><text:p>tdup</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT12\"><text:p>ttrail</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT.H\"><text:p>tdot</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"P5Y\"><text:p>tday</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT12X\"><text:p>tunit</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT1S\"/>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT1M\"/>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"PT1H\"/>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"P\"/>"
                + "<table:table-cell office:value-type=\"string\"><text:p><text:s text:c=\"abc\"/>x</text:p></table:table-cell>"
                + "<table:table-cell table:number-columns-repeated=\"16000\"/>"
                + "</table:table-row>"
                + "<table:table-row table:number-rows-repeated=\"1048500\">"
                + "<table:table-cell table:number-columns-repeated=\"16384\"/>"
                + "</table:table-row>"
                + "</table:table>"
                + "<table:table table:name=\"\"/>"
                + "<table:table table:name=\"DupName_With_Very_Very_Very_Long_Title_Exceeding_31\"/>"
                + "<table:table table:name=\"DupName_With_Very_Very_Very_Long_Title_Exceeding_31\"/>"
                + "</office:spreadsheet></office:body></office:document-content>";

        byte[] ods = buildZip(
                new Object[] {"mimetype", OdsCodec.ODS_MIME_TYPE, Boolean.TRUE},
                new Object[] {"styles.xml", "<s/>"},
                new Object[] {"content.xml", contentXml});

        try (Workbook wb = OdsCodec.readToWorkbook(new ByteArrayInputStream(ods))) {
            Assertions.assertEquals(4, wb.getNumberOfSheets());
            Row r0 = wb.getSheet("LibreSheet").getRow(0);
            Assertions.assertEquals("A  B\tC\nD\nE", r0.getCell(0).getStringCellValue());
            Assertions.assertEquals(12.5, r0.getCell(1).getNumericCellValue(), 1e-9);
            Assertions.assertEquals(12.5, r0.getCell(2).getNumericCellValue(), 1e-9);
            Assertions.assertTrue(r0.getCell(3).getBooleanCellValue());
            Assertions.assertTrue(DateUtil.isCellDateFormatted(r0.getCell(4)));
            Assertions.assertEquals(-1.5208333333, r0.getCell(5).getNumericCellValue(), 1e-6);
            Assertions.assertEquals(99.95, r0.getCell(6).getNumericCellValue(), 1e-9);
            Assertions.assertEquals(0.25, r0.getCell(7).getNumericCellValue(), 1e-9);
            Assertions.assertEquals("B1+C1", r0.getCell(8).getCellFormula());
            Assertions.assertEquals("fallback", r0.getCell(9).getStringCellValue());
            Assertions.assertEquals("tfall", r0.getCell(10).getStringCellValue());
            Assertions.assertEquals("nfall", r0.getCell(11).getStringCellValue());
            Assertions.assertEquals(1.0 / 86400.0, r0.getCell(19).getNumericCellValue(), 1e-12);
            Assertions.assertEquals(1.0 / 1440.0, r0.getCell(20).getNumericCellValue(), 1e-12);
            Assertions.assertEquals(1.0 / 24.0, r0.getCell(21).getNumericCellValue(), 1e-12);
            Assertions.assertEquals(0.0, r0.getCell(22).getNumericCellValue(), 1e-12);
        }
    }

    @Test
    void testJdbcOdsCrudAndMetaData(@TempDir Path tempDir) throws Exception {
        Path odsFile = tempDir.resolve("sample.ods");
        String url = "jdbc:ods:" + odsFile.toUri().toASCIIString();

        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            Assertions.assertFalse(conn.isReadOnly());
            Assertions.assertFalse(conn.isClosed());

            DatabaseMetaData md = conn.getMetaData();
            Assertions.assertEquals(
                    "LibreOffice Calc / OpenDocument Spreadsheet", md.getDatabaseProductName());
            Assertions.assertEquals("ODF 1.2", md.getDatabaseProductVersion());

            stmt.executeUpdate("CREATE TABLE ITEMS (ID INT, LABEL VARCHAR(100), DT DATE)");
            try (PreparedStatement ps = conn.prepareStatement(
                    "INSERT INTO ITEMS (ID, LABEL, DT) VALUES (?, ?, ?)")) {
                ps.setDouble(1, 1.0);
                ps.setString(2, "Alpha");
                ps.setDate(3, Date.valueOf(LocalDate.of(2026, 3, 10)));
                ps.execute();

                ps.setDouble(1, 2.0);
                ps.setNull(2, java.sql.Types.VARCHAR);
                ps.setDate(3, Date.valueOf(LocalDate.of(2026, 3, 11)));
                ps.execute();
            }
        }

        // Re-open via jdbc:xls: scheme pointing to .ods file
        String xlsUrlForOds = "jdbc:xls:" + odsFile.toUri().toASCIIString();
        try (Connection conn = DriverManager.getConnection(xlsUrlForOds);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM ITEMS")) {
            Assertions.assertEquals(3, rs.getMetaData().getColumnCount());
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(1.0, rs.getDouble(1), 1e-9);
            Assertions.assertEquals("Alpha", rs.getString(2));
            Assertions.assertEquals(Date.valueOf(LocalDate.of(2026, 3, 10)), rs.getObject(3));

            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(2.0, rs.getDouble(1), 1e-9);
            Assertions.assertNull(rs.getString(2));
            Assertions.assertTrue(rs.wasNull());
            Assertions.assertFalse(rs.next());

            stmt.execute("CREATE TABLE KEEP_ME(ID INT)");
            stmt.execute("DROP TABLE ITEMS");
        }

        // Streaming read mode now succeeds on .ods archives
        try (Connection streamConn = DriverManager.getConnection(url + "?readStreaming=true")) {
            Assertions.assertTrue(streamConn.isReadOnly());
        }
    }

    @Test
    void testSecurityRejectsXxeDuplicateAndTraversalEntries() throws IOException {
        String xxeContent = "<?xml version=\"1.0\"?>"
                + "<!DOCTYPE foo [<!ENTITY xxe SYSTEM \"file:///etc/passwd\">]>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\">&xxe;"
                + "</office:document-content>";
        byte[] xxeOds = buildZip(new Object[] {"content.xml", xxeContent});
        Assertions.assertThrows(
                IOException.class, () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(xxeOds)));

        byte[] traversalOds = buildZip(new Object[] {"../evil.xml", "<a/>"});
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(traversalOds)));

        byte[] absOds = buildZip(new Object[] {"/etc/passwd", "<a/>"});
        Assertions.assertThrows(
                IOException.class, () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(absOds)));

        byte[] singleA = buildZip(new Object[] {"content.xml", "<a/>"});
        byte[] singleB = buildZip(new Object[] {"content.xml", "<b/>"});
        ByteArrayOutputStream dupStream = new ByteArrayOutputStream();
        int firstCd = findCentralDirOffset(singleA);
        dupStream.write(singleA, 0, firstCd);
        dupStream.write(singleB);
        byte[] dupOds = dupStream.toByteArray();
        Assertions.assertThrows(
                IOException.class, () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(dupOds)));

        byte[] wrongMime = buildZip(
                new Object[] {"mimetype", "application/vnd.oasis.opendocument.text", Boolean.TRUE},
                new Object[] {"content.xml", "<a/>"});
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(wrongMime)));

        byte[] missingContent =
                buildZip(new Object[] {"mimetype", OdsCodec.ODS_MIME_TYPE, Boolean.TRUE});
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(missingContent)));

        byte[] malformedXml = buildZip(new Object[] {"content.xml", "<office:broken"});
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(malformedXml)));

        // Rejects archives with exactly 1001 entries (boundary: MAX_ZIP_ENTRIES = 1000)
        // and verifies 1000 entries succeeds
        ByteArrayOutputStream maxOkOut = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(maxOkOut, StandardCharsets.UTF_8)) {
            zip.putNextEntry(new ZipEntry("content.xml"));
            zip.write(("<office:document-content"
                    + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                    + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\">"
                    + "<office:body><office:spreadsheet><table:table table:name=\"Ok\"/>"
                    + "</office:spreadsheet></office:body></office:document-content>")
                    .getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
            for (int i = 1; i < 1000; i++) {
                zip.putNextEntry(new ZipEntry("e" + i + ".txt"));
                zip.closeEntry();
            }
        }
        try (Workbook wb = OdsCodec.readToWorkbook(new ByteArrayInputStream(maxOkOut.toByteArray()))) {
            Assertions.assertEquals(1, wb.getNumberOfSheets());
        }

        ByteArrayOutputStream manyOut = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(manyOut, StandardCharsets.UTF_8)) {
            for (int i = 0; i <= 1000; i++) {
                zip.putNextEntry(new ZipEntry("e" + i + ".txt"));
                zip.closeEntry();
            }
        }
        byte[] manyEntries = manyOut.toByteArray();
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(manyEntries)));

        Assertions.assertThrows(IllegalArgumentException.class,
                () -> OdsCodec.readToWorkbook(null));
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> OdsCodec.writeFromWorkbook(null, new ByteArrayOutputStream()));
        Assertions.assertThrows(
                IllegalArgumentException.class,
                () -> OdsCodec.writeFromWorkbook(OdsCodec.createEmptyWorkbook(), null));
    }

    @Test
    void testFormulaConversionHelpers() {
        Assertions.assertEquals("A2+B2", OdsCodec.convertOdfFormulaToExcel("of:=[.A2]+[.B2]"));
        Assertions.assertEquals("SUM(A2:A4)",
                OdsCodec.convertOdfFormulaToExcel("of:=SUM([.A2:.A4])"));
        Assertions.assertEquals("$A$2*2", OdsCodec.convertOdfFormulaToExcel("of:=[.$A$2]*2"));
        Assertions.assertEquals("Ref!A1+8", OdsCodec.convertOdfFormulaToExcel("of:=[$Ref.A1]+8"));
        Assertions.assertEquals(
                "Ref!A1:B4", OdsCodec.convertOdfFormulaToExcel("of:=[$Ref.A1:.B4]"));
        Assertions.assertEquals(
                "'My Sheet'!$A$1:$B$2",
                OdsCodec.convertOdfFormulaToExcel("of:=[$'My Sheet'.$A$1:.$B$2]"));
        Assertions.assertEquals(
                "'A:B'!C1", OdsCodec.convertOdfFormulaToExcel("of:=[$'A:B'.C1]"));
        Assertions.assertEquals(
                "'O''B'!C1", OdsCodec.convertOdfFormulaToExcel("of:=[$'O''B'.C1]"));
        Assertions.assertEquals(
                "CONCATENATE(\"a;b\",\"c\")",
                OdsCodec.convertOdfFormulaToExcel("of:=CONCATENATE(\"a;b\";\"c\")"));
        Assertions.assertEquals(
                "\"x\"\"y\"", OdsCodec.convertOdfFormulaToExcel("of:=\"x\"\"y\""));
        Assertions.assertEquals("NO_DOT", OdsCodec.convertOdfFormulaToExcel("of:=[NO_DOT]"));
        Assertions.assertEquals("S!A1", OdsCodec.convertOdfFormulaToExcel("of:=[S.A1]"));
        Assertions.assertEquals("SUM(A1:A5)", OdsCodec.convertOdfFormulaToExcel("=SUM(A1:A5)"));
        Assertions.assertNull(OdsCodec.convertOdfFormulaToExcel(null));
        Assertions.assertNull(OdsCodec.convertOdfFormulaToExcel("of:="));
        Assertions.assertEquals("C1", OdsCodec.convertOdfFormulaToExcel("C1"));

        Assertions.assertEquals("of:=[.A2]+[.B2]", OdsCodec.convertExcelFormulaToOdf("A2+B2"));
        Assertions.assertEquals(
                "of:=SUM([.A2:.A4])", OdsCodec.convertExcelFormulaToOdf("SUM(A2:A4)"));
        Assertions.assertEquals("of:=[.$A$2]*2", OdsCodec.convertExcelFormulaToOdf("$A$2*2"));
        Assertions.assertEquals("of:=[$Ref.A1]+8", OdsCodec.convertExcelFormulaToOdf("Ref!A1+8"));
        Assertions.assertEquals(
                "of:=[$Ref.A1:.B4]", OdsCodec.convertExcelFormulaToOdf("Ref!A1:B4"));
        Assertions.assertEquals(
                "of:=[$'My Sheet'.$A$1:.$B$2]",
                OdsCodec.convertExcelFormulaToOdf("'My Sheet'!$A$1:$B$2"));
        Assertions.assertEquals(
                "of:=CONCATENATE(\"a,b\";\"c\")",
                OdsCodec.convertExcelFormulaToOdf("CONCATENATE(\"a,b\",\"c\")"));
        Assertions.assertEquals(
                "of:=LOG10([.A1])", OdsCodec.convertExcelFormulaToOdf("LOG10(A1)"));
        Assertions.assertNull(OdsCodec.convertExcelFormulaToOdf(""));
        Assertions.assertNull(OdsCodec.convertExcelFormulaToOdf(null));
    }

    @Test
    void testWrittenContentXmlContainsOfNamespaceAndAutomaticStyles() throws IOException {
        byte[] bytes;
        try (Workbook wb = OdsCodec.createEmptyWorkbook()) {
            Sheet sheet = wb.createSheet("Meta");
            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));
            Row r0 = sheet.createRow(0);
            r0.createCell(0).setCellValue(true);
            Cell d = r0.createCell(1);
            d.setCellValue(LocalDate.of(2026, 5, 1).atStartOfDay());
            d.setCellStyle(dateStyle);
            r0.createCell(2).setCellValue(false);
            r0.createCell(3).setCellFormula("SUM(A1:B1)");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            OdsCodec.writeFromWorkbook(wb, out);
            bytes = out.toByteArray();
        }
        String contentXml = null;
        try (ZipInputStream zip = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            ZipEntry e;
            while ((e = zip.getNextEntry()) != null) {
                if ("content.xml".equals(e.getName())) {
                    contentXml = new String(zip.readAllBytes(), StandardCharsets.UTF_8);
                }
            }
        }
        Assertions.assertNotNull(contentXml);
        Assertions.assertTrue(
                contentXml.contains("xmlns:of=\"urn:oasis:names:tc:opendocument:xmlns:of:1.2\""));
        Assertions.assertTrue(contentXml.contains("xmlns:calcext="));
        Assertions.assertTrue(contentXml.contains("<office:automatic-styles>"));
        Assertions.assertTrue(contentXml.contains("number:boolean-style"));
        Assertions.assertTrue(contentXml.contains("table:style-name=\"ce_bool\""));
        Assertions.assertTrue(contentXml.contains("calcext:value-type=\"boolean\""));
        Assertions.assertTrue(
                contentXml.contains("office:boolean-value=\"false\"")
                        && contentXml.contains("<text:p>FALSE</text:p>"));
        Assertions.assertTrue(contentXml.contains("table:formula=\"of:=SUM([.A1:.B1])\""));
    }

    @Test
    void testAdditionalBranchesAndEdgeCases() throws IOException {
        // Entry name safety branches: empty, null byte, leading backslash
        for (String badName : new String[] {"", "a\0b", "\\evil.xml", "a/b/../c"}) {
            byte[] bad = buildZip(new Object[] {badName, "<a/>"});
            Assertions.assertThrows(
                    IOException.class,
                    () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(bad)));
        }

        // Write edge cases: single empty row, trailing blank, ERROR cell, formula ERROR
        byte[] bytes;
        try (Workbook wb = OdsCodec.createEmptyWorkbook()) {
            Sheet sheet = wb.createSheet("Edge");
            Row r0 = sheet.createRow(0);
            r0.createCell(0).setCellValue("H");
            r0.createCell(1).setCellErrorValue((byte) 7);
            r0.createCell(2).setCellFormula("1/0");
            r0.createCell(3).setBlank();
            // r1 intentionally left null (single empty row gap)
            Row r2 = sheet.createRow(2);
            r2.createCell(0).setCellValue("AfterOneGap");
            r2.createCell(1).setBlank();
            r2.createCell(2).setBlank();
            // r3 and r4 null (multi empty row gap)
            Row r5 = sheet.createRow(5);
            r5.createCell(0).setCellValue("AfterTwoGaps");
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            OdsCodec.writeFromWorkbook(wb, out);
            bytes = out.toByteArray();
        }
        try (Workbook wb = OdsCodec.readToWorkbook(new ByteArrayInputStream(bytes))) {
            Assertions.assertEquals(
                    "AfterOneGap", wb.getSheet("Edge").getRow(2).getCell(0).getStringCellValue());
            Assertions.assertEquals(
                    "AfterTwoGaps", wb.getSheet("Edge").getRow(5).getCell(0).getStringCellValue());
        }

        // Read edge cases: covered-table-cell, empty/invalid attrs, ISO date w/o T, P2D, duplicates
        String contentXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\""
                + " office:version=\"1.2\">"
                + "<office:body><office:spreadsheet>"
                + "<table:table-cell/>"
                + "<table:table table:name=\"S\">"
                + "<table:table-row table:number-rows-repeated=\"0\">"
                + "<table:covered-table-cell office:value-type=\"string\"><text:p>cov</text:p></table:covered-table-cell>"
                + "<table:table-cell office:value-type=\"float\" office:value=\"\"><text:p>ef</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"float\"/>"
                + "<table:table-cell office:value-type=\"boolean\"><text:p>eb</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"string\"/>"
                + "<table:table-cell office:value-type=\"date\" office:date-value=\"2026-04-01\"/>"
                + "<table:table-cell office:value-type=\"time\" office:time-value=\"P2D\"/>"
                + "<table:table-cell table:formula=\"\"/>"
                + "<table:table-cell table:formula=\"of:=+++\"><text:p>ffall</text:p></table:table-cell>"
                + "<table:table-cell office:value-type=\"string\"><text:p><text:other/>ok</text:p></table:table-cell>"
                + "<table:table-cell><text:p></text:p></table:table-cell>"
                + "<table:table-cell/>"
                + "loose-text"
                + "</table:table-row>"
                + "<table:table-row table:number-rows-repeated=\"-2\"/>"
                + "</table:table>"
                + "<table:table table:name=\"S\"/>"
                + "<table:table table:name=\"Empty\"/>"
                + "<table:table-row/>"
                + "</office:spreadsheet></office:body></office:document-content>";
        byte[] ods = buildZip(new Object[] {"content.xml", contentXml});
        try (Workbook wb = OdsCodec.readToWorkbook(new ByteArrayInputStream(ods))) {
            Assertions.assertEquals(3, wb.getNumberOfSheets());
            Row r0 = wb.getSheet("S").getRow(0);
            Assertions.assertEquals("cov", r0.getCell(0).getStringCellValue());
            Assertions.assertEquals("ef", r0.getCell(1).getStringCellValue());
            Assertions.assertEquals("eb", r0.getCell(3).getStringCellValue());
            Assertions.assertEquals("", r0.getCell(4).getStringCellValue());
            Assertions.assertTrue(DateUtil.isCellDateFormatted(r0.getCell(5)));
            Assertions.assertEquals(2.0, r0.getCell(6).getNumericCellValue(), 1e-9);
            Assertions.assertEquals("ok", r0.getCell(9).getStringCellValue());
            Assertions.assertNotNull(wb.getSheet("S_1"));
        }

        // Rejects sheet exceeding MAX_ROW_INDEX
        String overflowXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " office:version=\"1.2\">"
                + "<office:body><office:spreadsheet>"
                + "<table:table table:name=\"Big\">"
                + "<table:table-row table:number-rows-repeated=\"1048576\"><table:table-cell/></table:table-row>"
                + "<table:table-row><table:table-cell office:value-type=\"string\"/></table:table-row>"
                + "</table:table>"
                + "</office:spreadsheet></office:body></office:document-content>";
        byte[] overflow = buildZip(new Object[] {"content.xml", overflowXml});
        Assertions.assertThrows(
                IOException.class,
                () -> OdsCodec.readToWorkbook(new ByteArrayInputStream(overflow)));

        // Rejects XML containing external entity reference without crashing parser
        String badFormulaXml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
                + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
                + " office:version=\"1.2\">"
                + "<office:body><office:spreadsheet>"
                + "<table:table table:name=\"F\">"
                + "<table:table-row><table:table-cell table:formula=\"of:= \"/></table:table-row>"
                + "<table:table-row><table:table-cell table:formula=\"of:=[.A1]\" office:value-type=\"unknown\"/></table:table-row>"
                + "</table:table>"
                + "</office:spreadsheet></office:body></office:document-content>";
        byte[] badFormula = buildZip(new Object[] {"content.xml", badFormulaXml});
        try (Workbook wb = OdsCodec.readToWorkbook(new ByteArrayInputStream(badFormula))) {
            Assertions.assertEquals(
                    "A1", wb.getSheet("F").getRow(1).getCell(0).getCellFormula());
        }
    }
}
