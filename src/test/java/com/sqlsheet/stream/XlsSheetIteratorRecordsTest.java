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
package com.sqlsheet.stream;

import java.io.ByteArrayInputStream;
import java.io.FileOutputStream;
import java.nio.ByteBuffer;
import java.nio.ByteOrder;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.Statement;
import java.util.List;
import org.apache.poi.hssf.record.NoteRecord;
import org.apache.poi.hssf.record.RKRecord;
import org.apache.poi.hssf.record.RecordInputStream;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Regression tests for {@link XlsSheetIterator} handling of {@link RKRecord} and {@link NoteRecord}.
 */
class XlsSheetIteratorRecordsTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static RKRecord createIntegerRkRecord(int row, int col, int intValue) {
        int encodedRk = (intValue << 2) | RKRecord.RK_INTEGER;
        ByteBuffer buf = ByteBuffer.allocate(14).order(ByteOrder.LITTLE_ENDIAN);
        buf.putShort(RKRecord.sid);
        buf.putShort((short) 10);
        buf.putShort((short) row);
        buf.putShort((short) col);
        buf.putShort((short) 0);
        buf.putInt(encodedRk);
        RecordInputStream ris = new RecordInputStream(new ByteArrayInputStream(buf.array()));
        ris.nextRecord();
        return new RKRecord(ris);
    }

    @Test
    void testRkRecordDecodedAndNoteRecordIgnored() throws Exception {
        Path xlsPath = tempDir.resolve("rk_note.xls");
        try (HSSFWorkbook wb = new HSSFWorkbook();
                FileOutputStream fos = new FileOutputStream(xlsPath.toFile())) {
            Sheet sheet = wb.createSheet("DATA");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("LABEL");
            Row data = sheet.createRow(1);
            Cell idCell = data.createCell(0);
            idCell.setCellValue(7);
            Cell labelCell = data.createCell(1);
            labelCell.setCellValue("hello");

            CreationHelper helper = wb.getCreationHelper();
            Drawing<?> drawing = sheet.createDrawingPatriarch();
            ClientAnchor anchor = helper.createClientAnchor();
            anchor.setCol1(1);
            anchor.setCol2(3);
            anchor.setRow1(1);
            anchor.setRow2(3);
            Comment comment = drawing.createCellComment(anchor);
            comment.setString(helper.createRichTextString("cell note text"));
            labelCell.setCellComment(comment);
            wb.write(fos);
        }

        // End-to-end streaming read must not emit "(TODO)" for cell comments/notes
        String url = "jdbc:xls:" + xlsPath.toUri().toASCIIString() + "?readStreaming=true";
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT ID, LABEL FROM DATA")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals(7, rs.getInt(1));
            Assertions.assertEquals("hello", rs.getString(2));
            Assertions.assertFalse(rs.next());
        }

        // Direct listener check for RKRecord and NoteRecord
        XlsSheetIterator it = new XlsSheetIterator(xlsPath.toUri().toURL(), "DATA");
        try {
            it.inRequiredSheet = true;
            int beforeCols = it.getColumns().size();
            it.setCurrentSheetRowIndex(0L);
            NoteRecord note = new NoteRecord();
            note.setRow(0);
            note.setColumn(1);
            it.processRecord(note);
            Assertions.assertEquals(beforeCols, it.getColumns().size());

            RKRecord rk = createIntegerRkRecord(0, 2, 42);
            it.processRecord(rk);
            Assertions.assertEquals(beforeCols + 1, it.getColumns().size());
            List<AbstractXlsSheetIterator.CellValueHolder> cols = it.getColumns();
            AbstractXlsSheetIterator.CellValueHolder last = cols.get(cols.size() - 1);
            Assertions.assertEquals(42.0, last.doubleValue, 0.0);
            Assertions.assertEquals("42", last.stringValue);
            Assertions.assertFalse(last.stringValue.contains("TODO"));
        } finally {
            it.onClose();
        }
    }
}
