/*
 * Copyright 2020 Andreas Reichel <andreas@manticore-projects.com>.
 *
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
package com.sqlsheet;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.DateFormatConverter;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.text.DateFormat;
import java.util.Locale;

/**
 * @author Andreas Reichel <andreas@manticore-projects.com>
 */
public class XlsFormulaTest {

    public static final int DEFAULT_HEADLINE = 1;
    public static final int DEFAULT_FIRST_COL = 0;

    private final Connection conn;

    private final String[] columnNames = {"A", "B", "C"};
    private final CellType[] cellTypes = {CellType.NUMERIC, CellType.NUMERIC, CellType.FORMULA};
    private final Object[][] cellValues = {
            {1d, 2d, "A2+B2"},
            {3d, 4d, "A3+B3"},
            {5d, 6d, "A4+B4"}
    };

    public XlsFormulaTest() throws SQLException, IOException, ClassNotFoundException {
        Workbook workBook = WorkbookFactory.create(true);
        Sheet sheet = workBook.createSheet("TestSheet1");
        int r = DEFAULT_HEADLINE - 1;
        Row row = sheet.createRow(r);
        for (int c = DEFAULT_FIRST_COL; c < columnNames.length + DEFAULT_FIRST_COL; c++) {
            Cell cell = row.createCell(c);
            cell.setCellValue(columnNames[c - DEFAULT_FIRST_COL]);
        }

        DataFormat dateFormat = workBook.createDataFormat();
        short dateFormatIndex =
                dateFormat.getFormat(
                        DateFormatConverter.convert(
                                Locale.US,
                                DateFormat.getDateInstance(DateFormat.SHORT, Locale.US)));

        CellStyle dateCellStyle = workBook.createCellStyle();
        dateCellStyle.setDataFormat(dateFormatIndex);

        while (r < 3 + DEFAULT_HEADLINE - 1) {
            r++;
            row = sheet.createRow(r);
            for (int c = DEFAULT_FIRST_COL; c < columnNames.length + DEFAULT_FIRST_COL; c++) {
                Cell cell = row.createCell(c);
                switch (cellTypes[c - DEFAULT_FIRST_COL]) {
                    case NUMERIC:
                        cell.setCellValue(
                                (Double) cellValues[r - DEFAULT_HEADLINE][c - DEFAULT_FIRST_COL]);
                        break;
                    case FORMULA:
                        cell.setCellFormula(
                                (String) cellValues[r - DEFAULT_HEADLINE][c - DEFAULT_FIRST_COL]);
                        break;
                }
            }
        }

        File file = File.createTempFile("DatabaseMetaData_", ".xlsx");
        // file.deleteOnExit();

        FileOutputStream fileOutputStream = new FileOutputStream(file);
        workBook.write(fileOutputStream);
        fileOutputStream.flush();
        fileOutputStream.close();

        conn =
                DriverManager.getConnection(
                        "jdbc:xls:"
                                + file.toURI().toASCIIString()
                                + "?headLine="
                                + DEFAULT_HEADLINE
                                + "&firstColumn="
                                + DEFAULT_FIRST_COL);
    }

    @BeforeAll
    public static void loadDriverClass() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @BeforeEach
    public void setUp() {}

    @AfterEach
    public void tearDown() {
        try {
            if (conn != null && !conn.isClosed()) {
                conn.close();
            }
        } catch (SQLException ex) {
            // nothing we could do
        }
    }

    @Test
    public void readFormulaValue() throws Exception {
        Statement statement = null;
        ResultSet resultSet = null;
        try {
            statement = conn.createStatement();
            resultSet = statement.executeQuery("SELECT * FROM TestSheet1");
            int r = 0;
            while (resultSet.next()) {
                Assertions.assertEquals(
                        resultSet.getDouble(columnNames[0]) + resultSet.getDouble(columnNames[1]),
                        resultSet.getDouble(columnNames[2]),
                        1E-12);
                r++;
            }
            Assertions.assertEquals(cellValues.length, r);

        } finally {
            if (resultSet != null && !resultSet.isClosed()) {
                try {
                    resultSet.close();
                } catch (SQLException ex1) {
                    // nothing we can do about
                }
            }

            if (statement != null && !statement.isClosed()) {
                try {
                    statement.close();
                } catch (SQLException ex1) {
                    // nothing we can do about
                }
            }
        }
    }

    @Test
    void testFormulaEdgeCases(@TempDir Path tempDir) throws Exception {
        Path xlsx = tempDir.resolve("formula_edge.xlsx");
        try (Workbook wb = WorkbookFactory.create(true)) {
            Sheet sheet = wb.createSheet("Edge");
            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("NUM_COL");
            header.createCell(1).setCellValue("DATE_COL");

            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Row r1 = sheet.createRow(1);
            r1.createCell(0).setCellValue(10d);
            Cell d1 = r1.createCell(1);
            d1.setCellFormula("DATE(2025,1,2)");
            d1.setCellStyle(dateStyle);

            Row r2 = sheet.createRow(2);
            r2.createCell(0).setCellFormula("\"text\"");
            r2.createCell(1).setCellFormula("TRUE");

            Row r3 = sheet.createRow(3);
            r3.createCell(0).setCellFormula("1/0");
            r3.createCell(1).setCellFormula("1/0");

            try (FileOutputStream fos = new FileOutputStream(xlsx.toFile())) {
                wb.write(fos);
            }
        }

        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement stmt = c.createStatement();
                ResultSet rs = stmt.executeQuery("SELECT * FROM Edge")) {
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("2025-01-02", rs.getString(2));
            Assertions.assertEquals("10", rs.getString(1));

            Assertions.assertTrue(rs.next());
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(2));
            Assertions.assertEquals("text", rs.getObject(1));
            Assertions.assertEquals(Boolean.TRUE, rs.getObject(2));

            Assertions.assertTrue(rs.next());
            Assertions.assertThrows(SQLException.class, () -> rs.getDouble(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getBoolean(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getString(1));
            Assertions.assertThrows(SQLException.class, () -> rs.getObject(1));
        }
    }
}
