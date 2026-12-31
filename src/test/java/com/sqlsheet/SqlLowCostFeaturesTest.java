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

import com.sqlsheet.parser.CreateTableStatement;
import com.sqlsheet.parser.DropTableStatement;
import com.sqlsheet.parser.InsertIntoStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
import com.sqlsheet.parser.WherePredicate;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for PR A low-cost SQL features: DDL IF (NOT) EXISTS, multi-row INSERT/batch, LIMIT/OFFSET, and WHERE
 * extensions.
 */
class SqlLowCostFeaturesTest {

    @TempDir
    Path tempDir;

    private String xlsxUrl(String name) {
        return "jdbc:xls:file:" + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private String odsUrl(String name) {
        return "jdbc:ods:file:" + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private static List<String> readStrings(ResultSet rs, int col) throws SQLException {
        List<String> out = new ArrayList<>();
        while (rs.next()) {
            out.add(rs.getString(col));
        }
        return out;
    }

    private static List<Integer> readInts(ResultSet rs, int col) throws SQLException {
        List<Integer> out = new ArrayList<>();
        while (rs.next()) {
            out.add(rs.getInt(col));
        }
        return out;
    }

    @Test
    void testCreateIfNotExistsAndDropIfExists() throws SQLException {
        String url = xlsxUrl("ddl.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE IF NOT EXISTS Items (ID INT, NAME VARCHAR(32))");
            Assertions.assertEquals(1, s.executeUpdate("INSERT INTO Items (ID, NAME) VALUES (1, 'A')"));
            // Second CREATE IF NOT EXISTS preserves existing data without throwing
            s.executeUpdate("CREATE TABLE IF NOT EXISTS items (ID INT, NAME VARCHAR(32))");
            try (ResultSet rs = s.executeQuery("SELECT * FROM Items")) {
                Assertions.assertEquals(List.of("A"), readStrings(rs, 2));
            }
            // Regular CREATE TABLE fails if sheet exists
            Assertions.assertThrows(
                    IllegalArgumentException.class,
                    () -> s.executeUpdate("CREATE TABLE Items (ID INT)"));

            // DROP IF EXISTS on absent sheet is a no-op returning 0
            Assertions.assertEquals(0, s.executeUpdate("DROP TABLE IF EXISTS Missing"));
            // Regular DROP throws on absent sheet
            Assertions.assertThrows(SQLException.class, () -> s.executeUpdate("DROP TABLE Missing"));
            // DROP IF EXISTS removes existing sheet
            Assertions.assertEquals(0, s.executeUpdate("DROP TABLE IF EXISTS Items"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT * FROM Items"));
        }
    }

    @Test
    void testCreateIfNotExistsOnOdsStreamingWriter() throws SQLException {
        String url = odsUrl("stream_ddl.ods") + "?writeStreaming=true";
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE IF NOT EXISTS Logs (ID INT, MSG VARCHAR(32))");
            Assertions.assertEquals(
                    2, s.executeUpdate("INSERT INTO Logs (ID, MSG) VALUES (1, 'first'), (2, 'second')"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("DROP TABLE IF EXISTS Logs"));
        }
        try (Connection c = DriverManager.getConnection(odsUrl("stream_ddl.ods"));
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM Logs")) {
            Assertions.assertEquals(List.of("first", "second"), readStrings(rs, 2));
        }
    }

    @Test
    void testMultiRowInsertAndPreparedStatementBatching() throws SQLException {
        String url = xlsxUrl("batch.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.addBatch("CREATE TABLE T (ID INT, NAME VARCHAR(32))");
            s.addBatch("INSERT INTO T (ID, NAME) VALUES (1, 'a'), (2, 'b')");
            s.addBatch("INSERT INTO T (ID, NAME) VALUES (3, 'c')");
            Assertions.assertThrows(IllegalArgumentException.class, () -> s.addBatch(null));
            int[] counts = s.executeBatch();
            Assertions.assertArrayEquals(new int[] {1, 2, 1}, counts);

            s.addBatch("INSERT INTO T (ID, NAME) VALUES (99, 'skip')");
            s.clearBatch();
            Assertions.assertArrayEquals(new int[0], s.executeBatch());

            // Mismatched column/value count
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("INSERT INTO T (ID, NAME) VALUES (4)"));

            try (PreparedStatement ps = c.prepareStatement("INSERT INTO T (ID, NAME) VALUES (?, ?), (?, ?)")) {
                ps.setInt(1, 4);
                ps.setString(2, "d");
                ps.setInt(3, 5);
                ps.setString(4, "e");
                Assertions.assertEquals(2, ps.executeUpdate());

                ps.clearParameters();
                ps.setInt(1, 6);
                Assertions.assertThrows(SQLException.class, ps::executeUpdate);

                ps.clearParameters();
                ps.setInt(1, 6);
                ps.setString(2, "f");
                ps.setInt(3, 7);
                ps.setString(4, "g");
                ps.addBatch();
                ps.clearBatch();
                Assertions.assertArrayEquals(new int[0], ps.executeBatch());

                ps.addBatch();
                ps.setInt(1, 8);
                ps.setString(2, "h");
                ps.setInt(3, 9);
                ps.setString(4, "i");
                ps.addBatch();
                Assertions.assertArrayEquals(new int[] {2, 2}, ps.executeBatch());
            }

            try (PreparedStatement ps = c.prepareStatement("UPDATE T SET NAME = ? WHERE ID = ?")) {
                ps.setString(1, "A");
                ps.setInt(2, 1);
                ps.addBatch();
                ps.setString(1, "Z");
                ps.setInt(2, 999);
                ps.addBatch();
                Assertions.assertArrayEquals(new int[] {1, 0}, ps.executeBatch());
            }

            try (ResultSet rs = s.executeQuery("SELECT * FROM T ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 2, 3, 4, 5, 6, 7, 8, 9), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE ID = 1")) {
                Assertions.assertEquals(List.of("A"), readStrings(rs, 2));
            }
        }
    }

    @Test
    void testLimitAndOffsetClauses() throws SQLException {
        String url = xlsxUrl("limit.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE N (ID INT, GRP VARCHAR(16))");
            s.executeUpdate(
                    "INSERT INTO N (ID, GRP) VALUES "
                            + "(5, 'a'), (2, 'b'), (4, 'a'), (1, 'a'), (3, 'a')");

            try (ResultSet rs = s.executeQuery("SELECT * FROM N ORDER BY ID LIMIT 2")) {
                Assertions.assertEquals(List.of(1, 2), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N ORDER BY ID LIMIT 2 OFFSET 2")) {
                Assertions.assertEquals(List.of(3, 4), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N ORDER BY ID LIMIT 1, 2")) {
                Assertions.assertEquals(List.of(2, 3), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N ORDER BY ID OFFSET 3")) {
                Assertions.assertEquals(List.of(4, 5), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N WHERE GRP = 'a' ORDER BY ID DESC LIMIT 2 OFFSET 1")) {
                Assertions.assertEquals(List.of(4, 3), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N LIMIT 0")) {
                Assertions.assertEquals(Collections.emptyList(), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N OFFSET 10")) {
                Assertions.assertEquals(Collections.emptyList(), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM N LIMIT 100")) {
                Assertions.assertEquals(5, readInts(rs, 1).size());
            }

            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT * FROM N LIMIT -1"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT * FROM N OFFSET -2"));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT * FROM N LIMIT 'abc'"));
        }
    }

    @Test
    void testBetweenLikeEscapeAndColumnComparisons() throws SQLException {
        String url = xlsxUrl("where_ext.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE W (ID INT, A INT, B INT, TAG VARCHAR(32))");
            s.executeUpdate(
                    "INSERT INTO W (ID, A, B, TAG) VALUES "
                            + "(1, 10, 20, '100%'),"
                            + "(2, 25, 25, 'a_b'),"
                            + "(3, 40, 30, 'aXb'),"
                            + "(4, NULL, 10, '1000'),"
                            + "(5, 15, NULL, 'plain')");

            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A BETWEEN 10 AND 25 ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 2, 5), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A NOT BETWEEN 10 AND 25 ORDER BY ID")) {
                Assertions.assertEquals(List.of(3), readInts(rs, 1));
            }
            try (PreparedStatement ps = c.prepareStatement("SELECT * FROM W WHERE A BETWEEN ? AND ? ORDER BY ID")) {
                ps.setInt(1, 15);
                ps.setInt(2, 40);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertEquals(List.of(2, 3, 5), readInts(rs, 1));
                }
                ps.setObject(1, null);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertEquals(Collections.emptyList(), readInts(rs, 1));
                }
            }

            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE TAG LIKE '100!%' ESCAPE '!'")) {
                Assertions.assertEquals(List.of(1), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE TAG LIKE 'a\\_b' ESCAPE '\\'")) {
                Assertions.assertEquals(List.of(2), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE TAG NOT LIKE 'a\\_b' ESCAPE '\\' ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 3, 4, 5), readInts(rs, 1));
            }
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT * FROM W WHERE TAG LIKE 'a%' ESCAPE '!!'"));

            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A < B ORDER BY ID")) {
                Assertions.assertEquals(List.of(1), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A <= B ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 2), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A = B ORDER BY ID")) {
                Assertions.assertEquals(List.of(2), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A != B ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 3), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A > B ORDER BY ID")) {
                Assertions.assertEquals(List.of(3), readInts(rs, 1));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM W WHERE A >= B ORDER BY ID")) {
                Assertions.assertEquals(List.of(2, 3), readInts(rs, 1));
            }
        }
    }

    @Test
    void testParserInterfaceDefaultsAndEdgeCases() throws SQLException {
        CreateTableStatement ct = new CreateTableStatement() {
            @Override
            public String getTable() {
                return "T";
            }

            @Override
            public List<String> getColumns() {
                return List.of("A");
            }

            @Override
            public List<String> getTypes() {
                return List.of("INT");
            }
        };
        Assertions.assertFalse(ct.isIfNotExists());

        DropTableStatement dt = () -> "T";
        Assertions.assertFalse(dt.isIfExists());

        InsertIntoStatement ii = new InsertIntoStatement() {
            @Override
            public String getTable() {
                return "T";
            }

            @Override
            public List<String> getColumns() {
                return List.of("A");
            }

            @Override
            public List<Object> getValues() {
                return Arrays.asList(1);
            }
        };
        Assertions.assertEquals(List.of(List.of(1)), ii.getValueRows());

        SelectStarStatement ss = () -> "T";
        Assertions.assertEquals(-1, ss.getLimit());
        Assertions.assertEquals(0, ss.getOffset());

        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * FROM T WHERE TAG LIKE 'a' ESCAPE ''"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * FROM T WHERE TAG LIKE 'a' ESCAPE NULL"));
        WherePredicate pred = WherePredicate.comparisonColumns("A", WherePredicate.Op.GTE, "B");
        Assertions.assertTrue(pred.evaluate(col -> "A".equals(col) ? 5 : 5, Collections.emptyList()));
        Assertions.assertFalse(pred.evaluate(col -> null, Collections.emptyList()));
    }
}
