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

import org.apache.poi.hssf.record.RKRecord;
import org.apache.poi.hssf.record.RecordInputStream;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.ByteArrayInputStream;
import java.io.FileOutputStream;
import java.nio.ByteBuffer;
import java.nio.ByteOrder;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;

class StreamDeepCoverageTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testXlsSheetIteratorMissingSheetAndRkRecord(@TempDir Path tempDir) throws Exception {
        Path xls = tempDir.resolve("rk.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            wb.createSheet("Real").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xls.toFile())) {
                wb.write(fos);
            }
        }
        // Missing sheet exercises r == null break in postConstruct
        XlsSheetIterator missing = new XlsSheetIterator(xls.toUri().toURL(), "NoSuchSheet");
        Assertions.assertTrue(missing.getColumns().isEmpty());
        missing.onClose();

        // RKRecord with valid 10-byte payload (row=0, col=0, xf=0, rk=0x3FF00000 => 1.0)
        ByteBuffer buf = ByteBuffer.allocate(14).order(ByteOrder.LITTLE_ENDIAN);
        buf.putShort(RKRecord.sid);
        buf.putShort((short) 10);
        buf.putShort((short) 0);
        buf.putShort((short) 0);
        buf.putShort((short) 0);
        buf.putInt(0x3FF00000);
        RecordInputStream ris = new RecordInputStream(new ByteArrayInputStream(buf.array()));
        ris.nextRecord();
        RKRecord rk = new RKRecord(ris);

        XlsSheetIterator it = new XlsSheetIterator(xls.toUri().toURL(), "Real");
        it.processRecord(rk);
        it.onClose();
        it.fileSystem = null;
        it.onClose();
    }

    @Test
    void testXlsxSheetIteratorCorruptFileAndExhaustedReader(@TempDir Path tempDir) throws Exception {
        Path corrupt = tempDir.resolve("corrupt.xlsx");
        Files.writeString(corrupt, "not a zip file");
        Assertions.assertThrows(SQLException.class,
                () -> new XlsxSheetIterator(corrupt.toUri().toURL(), "S"));

        Path xlsx = tempDir.resolve("tiny.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        XlsxSheetIterator xit = new XlsxSheetIterator(xlsx.toUri().toURL(), "S");
        while (xit.reader.hasNext()) {
            xit.processNextEvent();
        }
        xit.processNextEvent(); // exhausted reader branch
        xit.reader = null;
        xit.processNextRecords(); // reader == null branch
        xit.onClose();
    }

    @Test
    void testStreamDatabaseMetaDataWithHeadLineGreaterThanOne(@TempDir Path tempDir)
            throws Exception {
        Path xlsx = tempDir.resolve("hl2.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet s = wb.createSheet("Data");
            s.createRow(0).createCell(0).setCellValue("TitleBanner");
            Row h = s.createRow(1);
            h.createCell(0).setCellValue("A");
            h.createCell(1).setCellValue("A"); // duplicate header
            Row d = s.createRow(2);
            d.createCell(0).setCellValue("v1");
            // col 1 intentionally null
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString()
                + "?readStreaming=true&headLine=2";
        try (Connection conn = DriverManager.getConnection(url);
                ResultSet cols = conn.getMetaData().getColumns(null, null, "Data", "%")) {
            Assertions.assertTrue(cols.next());
            Assertions.assertEquals("A", cols.getString(4));
            Assertions.assertTrue(cols.next());
            Assertions.assertEquals("A_1", cols.getString(4));
            Assertions.assertFalse(cols.next());
        }
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Data")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("v1", rs.getObject(1));
        }
    }
}
