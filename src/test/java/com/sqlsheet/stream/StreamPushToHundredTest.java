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

import org.apache.poi.hssf.eventusermodel.dummyrecord.LastCellOfRowDummyRecord;
import org.apache.poi.hssf.eventusermodel.dummyrecord.MissingCellDummyRecord;
import org.apache.poi.hssf.record.BOFRecord;
import org.apache.poi.hssf.record.BoundSheetRecord;
import org.apache.poi.hssf.record.SSTRecord;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileOutputStream;
import java.io.IOException;
import java.lang.reflect.Proxy;
import java.net.URL;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Properties;

class StreamPushToHundredTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testStreamConnectionCloseIoErrorAndGetInt(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("s.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            wb.createSheet("S").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        Properties p = new Properties();
        p.setProperty("headLine", "2");
        try (XlsStreamConnection sc = new XlsStreamConnection(xlsx.toUri().toURL(), p)) {
            Assertions.assertEquals(2, sc.getInt("headLine", 1));
            sc.workbook = (Workbook) Proxy.newProxyInstance(
                    Workbook.class.getClassLoader(),
                    new Class<?>[]{Workbook.class},
                    (proxy, method, args) -> {
                        if ("close".equals(method.getName())) {
                            throw new IOException("close fail");
                        }
                        return null;
                    });
            sc.close();
            Assertions.assertTrue(sc.isClosed());
        }
    }

    @Test
    void testStreamingMetaDataErrorAndNoData(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("smeta.xlsx");
        try (Workbook wb = new XSSFWorkbook()) {
            Sheet err = wb.createSheet("Err");
            err.createRow(0).createCell(0).setCellValue("E");
            err.createRow(1).createCell(0).setCellErrorValue((byte) 7);

            Sheet boolS = wb.createSheet("BoolS");
            Row bh = boolS.createRow(0);
            bh.createCell(0).setCellValue("B");
            bh.createCell(1).setCellValue("BL");
            bh.createCell(2).setCellValue("F");
            Row br = boolS.createRow(1);
            br.createCell(0).setCellValue(true);
            br.createCell(1).setBlank();
            br.createCell(2).setCellFormula("1+2");

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            Assertions.assertThrows(RuntimeException.class,
                    () -> stmt.executeQuery("SELECT * FROM Err"));
            try (ResultSet rs = stmt.executeQuery("SELECT * FROM BoolS")) {
                Assertions.assertEquals(3, rs.getMetaData().getColumnCount());
            }
        }
    }

    @Test
    void testAbstractIteratorErrorPropagationAndXlsRecords(@TempDir Path tempDir) throws Exception {
        Path xls = tempDir.resolve("recs2.xls");
        try (Workbook wb = new HSSFWorkbook()) {
            wb.createSheet("S1").createRow(0).createCell(0).setCellValue("H");
            try (FileOutputStream fos = new FileOutputStream(xls.toFile())) {
                wb.write(fos);
            }
        }
        XlsSheetIterator it = new XlsSheetIterator(xls.toUri().toURL(), "S1");
        it.processRecord(new BoundSheetRecord("S1"));
        it.orderedBSRs = null;
        it.sheetIndex = -1;
        BOFRecord bof = new BOFRecord();
        bof.setType(BOFRecord.TYPE_WORKSHEET);
        it.processRecord(bof);
        it.processRecord(new SSTRecord());
        it.processRecord(new MissingCellDummyRecord(1, 0));
        it.processRecord(new LastCellOfRowDummyRecord(1, 0));
        it.onClose();
        it.onClose();

        // AbstractXlsSheetIterator.next() wraps SQLException in RuntimeException
        AbstractXlsSheetIterator failing = new AbstractXlsSheetIterator(new URL("file:///x"), "S") {
            @Override
            protected void postConstruct() {
                // no-op
            }

            @Override
            protected void processNextRecords() throws SQLException {
                throw new SQLException("boom");
            }

            @Override
            protected void onClose() {
                // no-op
            }
        };
        failing.setColumns(failing.getColumns());
        Assertions.assertThrows(RuntimeException.class, failing::next);
    }
}
