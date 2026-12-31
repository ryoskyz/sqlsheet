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
package com.sqlsheet;

import com.sqlsheet.parser.OrderByItem;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.UUID;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Unit and JDBC integration tests for SQL {@code ORDER BY} support. */
class OrderByTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static List<String> collectColumn(Statement stmt, String sql, int colIndex)
            throws SQLException {
        List<String> out = new ArrayList<>();
        try (ResultSet rs = stmt.executeQuery(sql)) {
            while (rs.next()) {
                Object v = rs.getObject(colIndex);
                out.add(v == null ? null : String.valueOf(v));
            }
        }
        return out;
    }

    private static Path createRichSortableWorkbook(Path tempDir, String fileName) throws Exception {
        Path file = tempDir.resolve(fileName);
        try (Workbook wb = new XSSFWorkbook();
                FileOutputStream fos = new FileOutputStream(file.toFile())) {
            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Sheet s = wb.createSheet("Items");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("GRP");
            h.createCell(1).setCellValue("SCORE");
            h.createCell(2).setCellValue("ACTIVE");
            h.createCell(3).setCellValue("CREATED");
            h.createCell(4).setCellValue("CALC");
            h.createCell(5).setCellValue("FULL NAME");

            // Row 1: B, 30, true, 2026-03-01, B2+1 (31), "charlie"
            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue("B");
            r1.createCell(1).setCellValue(30.0);
            r1.createCell(2).setCellValue(true);
            Cell d1 = r1.createCell(3);
            d1.setCellValue(LocalDate.of(2026, 3, 1).atStartOfDay());
            d1.setCellStyle(dateStyle);
            r1.createCell(4).setCellFormula("B2+1");
            r1.createCell(5).setCellValue("charlie");

            // Row 2: A, null, false, 2026-01-01, null, "alice"
            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue("A");
            r2.createCell(2).setCellValue(false);
            Cell d2 = r2.createCell(3);
            d2.setCellValue(LocalDate.of(2026, 1, 1).atStartOfDay());
            d2.setCellStyle(dateStyle);
            r2.createCell(5).setCellValue("alice");

            // Row 3: A, 10, true, 2026-02-01, B4+1 (11), "bob"
            Row r3 = s.createRow(3);
            r3.createCell(0).setCellValue("A");
            r3.createCell(1).setCellValue(10.0);
            r3.createCell(2).setCellValue(true);
            Cell d3 = r3.createCell(3);
            d3.setCellValue(LocalDate.of(2026, 2, 1).atStartOfDay());
            d3.setCellStyle(dateStyle);
            r3.createCell(4).setCellFormula("B4+1");
            r3.createCell(5).setCellValue("bob");

            // Row 4: B, 20, false, 2026-01-15, B5+1 (21), "delta"
            Row r4 = s.createRow(4);
            r4.createCell(0).setCellValue("B");
            r4.createCell(1).setCellValue(20.0);
            r4.createCell(2).setCellValue(false);
            Cell d4 = r4.createCell(3);
            d4.setCellValue(LocalDate.of(2026, 1, 15).atStartOfDay());
            d4.setCellStyle(dateStyle);
            r4.createCell(4).setCellFormula("B5+1");
            r4.createCell(5).setCellValue("delta");

            wb.write(fos);
        }
        return file;
    }

    @Test
    void testOrderByTypesNullsMultiKeyAndOrdinals(@TempDir Path tempDir) throws Exception {
        Path file = createRichSortableWorkbook(tempDir, "sort.xlsx");
        String url = "jdbc:xls:" + file.toUri().toASCIIString();

        try (Connection conn = DriverManager.getConnection(url);
                Statement stmt = conn.createStatement()) {
            // Original sheet order
            Assertions.assertEquals(
                    Arrays.asList("charlie", "alice", "bob", "delta"),
                    collectColumn(stmt, "SELECT * FROM Items", 6));

            // Numeric ASC (default NULLS LAST)
            Assertions.assertEquals(
                    Arrays.asList("bob", "delta", "charlie", "alice"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY SCORE ASC", 6));

            // Numeric DESC (default NULLS FIRST)
            Assertions.assertEquals(
                    Arrays.asList("alice", "charlie", "delta", "bob"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY SCORE DESC", 6));

            // Explicit NULLS FIRST / NULLS LAST
            Assertions.assertEquals(
                    Arrays.asList("alice", "bob", "delta", "charlie"),
                    collectColumn(
                            stmt, "SELECT * FROM Items ORDER BY SCORE ASC NULLS FIRST", 6));
            Assertions.assertEquals(
                    Arrays.asList("charlie", "delta", "bob", "alice"),
                    collectColumn(
                            stmt, "SELECT * FROM Items ORDER BY SCORE DESC NULLS LAST", 6));

            // Multi-column sort: GRP ASC, SCORE DESC NULLS LAST
            Assertions.assertEquals(
                    Arrays.asList("bob", "alice", "charlie", "delta"),
                    collectColumn(
                            stmt,
                            "SELECT * FROM Items ORDER BY GRP ASC, SCORE DESC NULLS LAST",
                            6));

            // Boolean sort
            Assertions.assertEquals(
                    Arrays.asList("alice", "delta", "charlie", "bob"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY ACTIVE ASC", 6));

            // Date sort
            Assertions.assertEquals(
                    Arrays.asList("alice", "delta", "bob", "charlie"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY CREATED ASC", 6));

            // Formula sort
            Assertions.assertEquals(
                    Arrays.asList("bob", "delta", "charlie", "alice"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY CALC ASC", 6));

            // Case-insensitive + underscore-to-space header matching + ordinal position
            Assertions.assertEquals(
                    Arrays.asList("delta", "charlie", "bob", "alice"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY full_name DESC", 6));
            Assertions.assertEquals(
                    Arrays.asList("delta", "charlie", "bob", "alice"),
                    collectColumn(stmt, "SELECT * FROM Items ORDER BY 6 DESC", 6));

            // Re-running plain SELECT * restores original sheet order (file not mutated)
            Assertions.assertEquals(
                    Arrays.asList("charlie", "alice", "bob", "delta"),
                    collectColumn(stmt, "SELECT * FROM Items", 6));

            // Cursor navigation checks on sorted ResultSet
            try (ResultSet rs = stmt.executeQuery("SELECT * FROM Items ORDER BY SCORE ASC")) {
                Assertions.assertTrue(rs.first());
                Assertions.assertTrue(rs.isFirst());
                Assertions.assertEquals("bob", rs.getString(6));
                Assertions.assertTrue(rs.last());
                Assertions.assertTrue(rs.isLast());
                Assertions.assertEquals("alice", rs.getString(6));
                rs.afterLast();
                Assertions.assertTrue(rs.isAfterLast());
                Assertions.assertFalse(rs.next());
            }

            // Unknown column & out-of-range ordinal
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeQuery("SELECT * FROM Items ORDER BY NO_SUCH_COL"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeQuery("SELECT * FROM Items ORDER BY 99"));
        }

        // Streaming read mode rejects ORDER BY explicitly
        try (Connection streamConn =
                DriverManager.getConnection(url + "?readStreaming=true");
                Statement streamStmt = streamConn.createStatement()) {
            SQLFeatureNotSupportedException ex =
                    Assertions.assertThrows(
                            SQLFeatureNotSupportedException.class,
                            () -> streamStmt.executeQuery(
                                    "SELECT * FROM Items ORDER BY SCORE ASC"));
            Assertions.assertEquals(XlsDriver.NOT_SUPPORTED_MESSAGE, ex.getMessage());
        }
    }

    @Test
    void testOrderByWorksOnOdsAndHandlesParserErrors() throws Exception {
        String ramOds = "ram:///sqlsheet-orderby-" + UUID.randomUUID() + ".ods";
        try (Connection conn = DriverManager.getConnection("jdbc:ods:" + ramOds);
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE T (K VARCHAR, V DOUBLE)");
            stmt.executeUpdate("INSERT INTO T (K, V) VALUES ('c', 3)");
            stmt.executeUpdate("INSERT INTO T (K, V) VALUES ('a', 1)");
            stmt.executeUpdate("INSERT INTO T (K, V) VALUES ('b', 2)");
            Assertions.assertEquals(
                    Arrays.asList("a", "b", "c"),
                    collectColumn(stmt, "SELECT * FROM T ORDER BY V ASC", 1));
            // Insert after ORDER BY resets rowOrder cleanly
            stmt.executeUpdate("INSERT INTO T (K, V) VALUES ('d', 4)");
            Assertions.assertEquals(
                    Arrays.asList("c", "a", "b", "d"),
                    collectColumn(stmt, "SELECT * FROM T", 1));
        }

        SqlSheetParser parser = new SqlSheetParser();
        SelectStarStatement parsed =
                (SelectStarStatement) parser.parse("SELECT * FROM T ORDER BY A ASC, 2 DESC NULLS LAST");
        Assertions.assertEquals(2, parsed.getOrderBy().size());
        OrderByItem first = parsed.getOrderBy().get(0);
        Assertions.assertEquals("A", first.getColumn());
        Assertions.assertEquals(0, first.getColumnIndex());
        Assertions.assertTrue(first.isAscending());
        Assertions.assertEquals(OrderByItem.NullOrdering.DEFAULT, first.getNullOrdering());
        Assertions.assertFalse(first.isNullsFirst());

        // Unsupported ORDER BY expressions and non-positive ordinal indices
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * FROM T ORDER BY 0"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T ORDER BY SUBSTRING(A, 1, 1)"));

        // Default getOrderBy() returns empty list
        SelectStarStatement dummy = () -> "T";
        Assertions.assertTrue(dummy.getOrderBy().isEmpty());
        OrderByItem nullOrderingFallback = new OrderByItem("X", false, null);
        Assertions.assertEquals(
                OrderByItem.NullOrdering.DEFAULT, nullOrderingFallback.getNullOrdering());
        Assertions.assertTrue(nullOrderingFallback.isNullsFirst());
    }

    @Test
    void testOrderByFormulaTypesMixedAndTies() throws Exception {
        try (Workbook wb = new XSSFWorkbook()) {
            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));
            Sheet s = wb.createSheet("Mix");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("ID");
            h.createCell(1).setCellValue("F_DATE");
            h.createCell(2).setCellValue("F_BOOL");
            h.createCell(3).setCellValue("F_STR");
            h.createCell(4).setCellValue("F_ERR");
            h.createCell(5).setCellValue("MIXED");

            Row r1 = s.createRow(1);
            r1.createCell(0).setCellValue("r1");
            Cell fd1 = r1.createCell(1);
            fd1.setCellFormula("DATE(2026,5,1)");
            fd1.setCellStyle(dateStyle);
            r1.createCell(2).setCellFormula("1=1");
            r1.createCell(3).setCellFormula("\"z\"");
            r1.createCell(4).setCellFormula("1/0");
            r1.createCell(5).setCellValue(10.0);

            Row r2 = s.createRow(2);
            r2.createCell(0).setCellValue("r2");
            Cell fd2 = r2.createCell(1);
            fd2.setCellFormula("DATE(2026,1,1)");
            fd2.setCellStyle(dateStyle);
            r2.createCell(2).setCellFormula("1=2");
            r2.createCell(3).setCellFormula("\"a\"");
            r2.createCell(4).setCellFormula("1/0");
            r2.createCell(5).setCellValue("text");

            Row r3 = s.createRow(3);
            r3.createCell(0).setCellValue("r3");
            Cell md = r3.createCell(5);
            md.setCellValue(47000.0);
            md.setCellStyle(dateStyle);

            Row r4 = s.createRow(4);
            r4.createCell(0).setCellValue("r4");
            r4.createCell(5).setCellValue(true);

            // Leave row 5 null (sparse sheet) and create row 6 with a blank cell
            Row r6 = s.createRow(6);
            r6.createCell(0).setCellValue("r6");
            r6.createCell(5).setBlank();

            XlsResultSet rs = new XlsResultSet(wb, s, 1, 0);
            // Mutate after metadata profiling (metadata rejects pre-existing ERROR cells)
            r3.createCell(4).setCellErrorValue((byte) 7);
            r4.createCell(4).setCellFormula("UNKNOWN_FN_XYZ()");

            rs.applyOrderBy(null);
            rs.applyOrderBy(List.of(new OrderByItem("F_DATE", true, OrderByItem.NullOrdering.DEFAULT)));
            rs.beforeFirst();
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("r2", rs.getString(1));
            rs.applyOrderBy(List.of(new OrderByItem("F_BOOL", true, OrderByItem.NullOrdering.DEFAULT)));
            rs.beforeFirst();
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("r2", rs.getString(1));
            rs.applyOrderBy(List.of(new OrderByItem("F_STR", true, OrderByItem.NullOrdering.DEFAULT)));
            rs.beforeFirst();
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("r2", rs.getString(1));
            rs.applyOrderBy(List.of(new OrderByItem("F_ERR", true, OrderByItem.NullOrdering.DEFAULT)));
            rs.applyOrderBy(List.of(new OrderByItem("MIXED", true, OrderByItem.NullOrdering.DEFAULT)));
            rs.beforeFirst();
            Assertions.assertTrue(rs.next());
            Assertions.assertEquals("r1", rs.getString(1));
            // Out-of-bounds cursor while rowOrder is active must not leak header or sparse rows
            rs.beforeFirst();
            Assertions.assertNull(rs.getCell(1));
            rs.afterLast();
            Assertions.assertNull(rs.getCell(1));
            rs.close();
        }
    }
}
