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

import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
import com.sqlsheet.parser.WherePredicate;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.Instant;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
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

/** Unit tests for SQL {@code WHERE} clause parsing and row filtering. */
class WhereClauseTest {

    @BeforeAll
    static void loadDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private static Path createSampleWorkbook(Path tempDir, String name) throws Exception {
        Path file = tempDir.resolve(name);
        try (Workbook wb = new XSSFWorkbook()) {
            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.createDataFormat().getFormat("yyyy-mm-dd"));

            Sheet s = wb.createSheet("Items");
            Row h = s.createRow(0);
            h.createCell(0).setCellValue("ID");
            h.createCell(1).setCellValue("ITEM NAME");
            h.createCell(2).setCellValue("PRICE");
            h.createCell(3).setCellValue("ACTIVE");
            h.createCell(4).setCellValue("RELEASED");

            Object[][] rows = {
                    {1.0, "Alpha.1", -5.5, Boolean.TRUE, LocalDate.of(2025, 1, 10)},
                    {2.0, "Beta_2", 10.0, Boolean.FALSE, LocalDate.of(2025, 6, 20)},
                    {3.0, "Gamma", 20.0, Boolean.TRUE, LocalDate.of(2026, 2, 1)},
                    {4.0, null, 15.0, Boolean.FALSE, null},
                    {5.0, "Alpha-3", 10.0, Boolean.TRUE, LocalDate.of(2025, 12, 31)}
            };
            for (int i = 0; i < rows.length; i++) {
                Row r = s.createRow(i + 1);
                r.createCell(0).setCellValue((Double) rows[i][0]);
                if (rows[i][1] != null) {
                    r.createCell(1).setCellValue((String) rows[i][1]);
                }
                r.createCell(2).setCellValue((Double) rows[i][2]);
                r.createCell(3).setCellValue((Boolean) rows[i][3]);
                if (rows[i][4] != null) {
                    Cell dc = r.createCell(4);
                    dc.setCellValue(((LocalDate) rows[i][4]).atStartOfDay());
                    dc.setCellStyle(dateStyle);
                }
            }
            // Leave row 6 null (sparse sheet)
            Row r7 = s.createRow(7);
            r7.createCell(0).setCellValue(6.0);
            r7.createCell(1).setCellValue("Delta");
            r7.createCell(2).setCellValue(0.0);
            r7.createCell(3).setCellValue(false);

            try (OutputStream out = Files.newOutputStream(file)) {
                wb.write(out);
            }
        }
        return file;
    }

    private static List<Integer> queryIds(Connection conn, String sql) throws SQLException {
        try (Statement stmt = conn.createStatement();
                ResultSet rs = stmt.executeQuery(sql)) {
            List<Integer> ids = new ArrayList<>();
            while (rs.next()) {
                ids.add(rs.getInt(1));
            }
            return ids;
        }
    }

    @Test
    void testComparisonsNullsLikeInAndLogicalOperators(@TempDir Path tempDir) throws Exception {
        Path xlsx = createSampleWorkbook(tempDir, "where.xlsx");
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString())) {
            Assertions.assertEquals(
                    List.of(2, 5), queryIds(conn, "SELECT * FROM Items WHERE PRICE = 10"));
            Assertions.assertEquals(
                    List.of(1, 3, 4, 6), queryIds(conn, "SELECT * FROM Items WHERE PRICE <> 10"));
            Assertions.assertEquals(
                    List.of(1), queryIds(conn, "SELECT * FROM Items WHERE PRICE < 0"));
            Assertions.assertEquals(
                    List.of(1, 6), queryIds(conn, "SELECT * FROM Items WHERE PRICE <= 0"));
            Assertions.assertEquals(
                    List.of(3), queryIds(conn, "SELECT * FROM Items WHERE PRICE > 15"));
            Assertions.assertEquals(
                    List.of(3, 4), queryIds(conn, "SELECT * FROM Items WHERE PRICE >= 15"));
            Assertions.assertEquals(
                    List.of(1), queryIds(conn, "SELECT * FROM Items WHERE PRICE = -5.5"));
            Assertions.assertEquals(
                    List.of(), queryIds(conn, "SELECT * FROM Items WHERE PRICE = -5"));
            Assertions.assertEquals(
                    List.of(3), queryIds(conn, "SELECT * FROM Items WHERE PRICE = +20"));

            // IS NULL / IS NOT NULL and underscore-to-space header matching
            Assertions.assertEquals(
                    List.of(4), queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME IS NULL"));
            Assertions.assertEquals(
                    List.of(1, 2, 3, 5, 6),
                    queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME IS NOT NULL"));

            // LIKE / NOT LIKE (including regex metacharacter '.')
            Assertions.assertEquals(
                    List.of(1, 5), queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME LIKE 'Alpha%'"));
            Assertions.assertEquals(
                    List.of(1), queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME LIKE 'Alpha._'"));
            Assertions.assertEquals(
                    List.of(2, 3, 6),
                    queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME NOT LIKE 'Alpha%'"));

            // IN / NOT IN (null rows excluded by SQL semantics)
            Assertions.assertEquals(
                    List.of(1, 3, 6), queryIds(conn, "SELECT * FROM Items WHERE ID IN (1, 3, 6)"));
            Assertions.assertEquals(
                    List.of(2, 4, 5),
                    queryIds(conn, "SELECT * FROM Items WHERE ID NOT IN (1, 3, 6)"));
            Assertions.assertEquals(
                    List.of(2, 3, 5, 6),
                    queryIds(conn, "SELECT * FROM Items WHERE ITEM_NAME NOT IN ('Alpha.1', NULL)"));

            // Boolean, Date, AND / OR / NOT / parentheses
            Assertions.assertEquals(
                    List.of(1, 3, 5), queryIds(conn, "SELECT * FROM Items WHERE ACTIVE = TRUE"));
            Assertions.assertEquals(
                    List.of(3),
                    queryIds(conn, "SELECT * FROM Items WHERE RELEASED > '2025-12-31'"));
            Assertions.assertEquals(
                    List.of(3, 5),
                    queryIds(
                            conn,
                            "SELECT * FROM Items WHERE (PRICE = 10 OR PRICE = 20) AND ACTIVE = TRUE"));
            Assertions.assertEquals(
                    List.of(1, 2, 4, 6),
                    queryIds(conn, "SELECT * FROM Items WHERE NOT (PRICE >= 10 AND ACTIVE = TRUE)"));

            // Combined WHERE + ORDER BY
            Assertions.assertEquals(
                    List.of(3, 5, 1),
                    queryIds(
                            conn,
                            "SELECT * FROM Items WHERE ACTIVE = TRUE ORDER BY PRICE DESC"));

            // Re-running plain SELECT clears previous rowOrder filter (legacy cursor stops at sparse row 6)
            Assertions.assertEquals(List.of(1, 2, 3, 4, 5), queryIds(conn, "SELECT * FROM Items"));
        }
    }

    @Test
    void testPreparedStatementParametersAndOds(@TempDir Path tempDir) throws Exception {
        Path xlsx = createSampleWorkbook(tempDir, "prep_where.xlsx");
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString())) {
            try (PreparedStatement ps = conn.prepareStatement(
                    "SELECT * FROM Items WHERE PRICE >= ? AND ITEM_NAME LIKE ? ORDER BY ID DESC")) {
                ps.setDouble(1, 10.0);
                ps.setString(2, "%a%");
                try (ResultSet rs = ps.executeQuery()) {
                    List<Integer> ids = new ArrayList<>();
                    while (rs.next()) {
                        ids.add(rs.getInt(1));
                    }
                    Assertions.assertEquals(List.of(5, 3, 2), ids);
                }
            }

            try (PreparedStatement ps =
                    conn.prepareStatement("SELECT * FROM Items WHERE ID IN (?, ?)")) {
                ps.setInt(1, 2);
                ps.setInt(2, 4);
                try (ResultSet rs = ps.executeQuery()) {
                    List<Integer> ids = new ArrayList<>();
                    while (rs.next()) {
                        ids.add(rs.getInt(1));
                    }
                    Assertions.assertEquals(List.of(2, 4), ids);
                }
            }

            // Missing parameter throws SQLException
            try (PreparedStatement ps =
                    conn.prepareStatement("SELECT * FROM Items WHERE ID = ?")) {
                Assertions.assertThrows(SQLException.class, ps::executeQuery);
            }
        }

        // Works on .ods via VFS2 ram://
        String odsUrl = "jdbc:ods:ram:///where-" + UUID.randomUUID() + ".ods";
        try (Connection conn = DriverManager.getConnection(odsUrl);
                Statement stmt = conn.createStatement()) {
            stmt.executeUpdate("CREATE TABLE T (ID DOUBLE, NAME VARCHAR)");
            stmt.executeUpdate("INSERT INTO T (ID, NAME) VALUES (1, 'one')");
            stmt.executeUpdate("INSERT INTO T (ID, NAME) VALUES (2, 'two')");
            Assertions.assertEquals(List.of(2), queryIds(conn, "SELECT * FROM T WHERE NAME = 'two'"));
        }

        // Supported in readStreaming=true mode (ORDER BY still rejected)
        try (Connection streamConn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString() + "?readStreaming=true");
                Statement stmt = streamConn.createStatement()) {
            try (ResultSet rs = stmt.executeQuery("SELECT * FROM Items WHERE ID = 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt(1));
                Assertions.assertFalse(rs.next());
            }
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> stmt.executeQuery("SELECT * FROM Items ORDER BY ID"));
        }
    }

    @Test
    void testPredicateDirectTypesParserErrorsAndDefaultInterface(@TempDir Path tempDir)
            throws Exception {
        // Direct WherePredicate coverage for Date, Timestamp, Time, Instant, String fallback, null params
        WherePredicate eqDate = WherePredicate.comparison("D", WherePredicate.Op.EQ, Date.valueOf("2026-01-02"), -1);
        Assertions.assertTrue(
                eqDate.evaluate(c -> Date.valueOf("2026-01-02"), null));
        Assertions.assertTrue(
                eqDate.evaluate(c -> "2026-01-02", List.of()));
        Assertions.assertFalse(
                eqDate.evaluate(c -> "not-a-date", List.of()));
        Assertions.assertFalse(
                eqDate.evaluate(c -> null, List.of()));

        Timestamp ts = Timestamp.from(Instant.parse("2026-01-02T00:00:00Z"));
        WherePredicate eqTs = WherePredicate.comparison("T", WherePredicate.Op.EQ, ts, -1);
        Assertions.assertTrue(eqTs.evaluate(c -> ts, List.of()));

        Time tm = Time.valueOf("12:30:00");
        WherePredicate eqTm = WherePredicate.comparison("TM", WherePredicate.Op.EQ, tm, -1);
        Assertions.assertTrue(eqTm.evaluate(c -> tm, List.of()));

        Instant inst = Instant.parse("2026-01-02T00:00:00Z");
        WherePredicate eqInst = WherePredicate.comparison("I", WherePredicate.Op.EQ, inst, -1);
        Assertions.assertTrue(eqInst.evaluate(c -> inst, List.of()));

        WherePredicate cmpBool = WherePredicate.comparison("B", WherePredicate.Op.EQ, Boolean.TRUE, -1);
        Assertions.assertTrue(cmpBool.evaluate(c -> Boolean.TRUE, List.of()));
        Assertions.assertFalse(cmpBool.evaluate(c -> Boolean.FALSE, List.of()));
        Assertions.assertFalse(
                WherePredicate.comparison("O", WherePredicate.Op.EQ, "x", -1)
                        .evaluate(c -> new Object(), List.of()));

        WherePredicate nullRight = WherePredicate.comparison("X", WherePredicate.Op.EQ, null, -1);
        Assertions.assertFalse(nullRight.evaluate(c -> 1.0, List.of()));

        WherePredicate likeNull = WherePredicate.like("S", null, -1, false);
        Assertions.assertFalse(likeNull.evaluate(c -> "abc", List.of()));
        Assertions.assertFalse(
                WherePredicate.like("S", "a%", -1, false).evaluate(c -> null, List.of()));

        WherePredicate inNull = WherePredicate.in("S", List.of("a"), List.of(-1), false);
        Assertions.assertFalse(inNull.evaluate(c -> null, List.of()));
        Assertions.assertEquals(1, inNull.getReferencedColumns().size());

        // Default SelectStarStatement.getWhere() returns null
        SelectStarStatement dummy = () -> "T";
        Assertions.assertNull(dummy.getWhere());

        // Parser error cases and edge paths
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertNull(
                ((SelectStarStatement) parser.parse("SELECT * FROM T")).getWhere());
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T WHERE A = (SELECT 1)"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T WHERE A IN (SELECT * FROM U)"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T WHERE A SIMILAR TO 'a%'"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T WHERE (A = 1, B = 2)"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM T WHERE A = NO_SUCH_FN('x')"));

        // Unknown column in WHERE clause
        Path xlsx = createSampleWorkbook(tempDir, "unknown_col.xlsx");
        try (Connection conn = DriverManager.getConnection(
                "jdbc:xls:" + xlsx.toUri().toASCIIString());
                Statement stmt = conn.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class,
                    () -> stmt.executeQuery("SELECT * FROM Items WHERE NO_SUCH_COL = 1"));
        }

        // Map-backed resolver smoke check for referenced columns
        WherePredicate parsed =
                ((SelectStarStatement) parser.parse(
                        "SELECT * FROM T WHERE A = 1 AND B = 'x'")).getWhere();
        Assertions.assertEquals(
                java.util.Set.of("A", "B"), parsed.getReferencedColumns());
        Map<String, Object> row = Map.of("A", 1.0, "B", "x");
        Assertions.assertTrue(parsed.evaluate(row::get, List.of()));
    }
}
