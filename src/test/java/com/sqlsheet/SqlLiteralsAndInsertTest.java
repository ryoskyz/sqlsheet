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

import com.sqlsheet.parser.SqlSheetParser;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for ANSI date/time literals, CURRENT_* keywords (#45), ILIKE (#46), and column-less INSERT (#47). */
class SqlLiteralsAndInsertTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String xlsxUrl(String name) {
        return "jdbc:xls:file:" + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private String odsUrl(String name) {
        return "jdbc:ods:file:" + tempDir.resolve(name).toString().replace('\\', '/');
    }

    private static List<Integer> readIds(ResultSet rs) throws SQLException {
        List<Integer> ids = new ArrayList<>();
        while (rs.next()) {
            ids.add(rs.getInt(1));
        }
        return ids;
    }

    @Test
    void testAnsiDateTimeLiteralsAndCurrentKeywords() throws SQLException {
        String url = xlsxUrl("literals.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE E (ID INT, DT DATE, TM TIME, TS TIMESTAMP)");
            s.executeUpdate(
                    "INSERT INTO E VALUES "
                            + "(1, DATE '2026-01-15', TIME '09:30:00', TIMESTAMP '2026-01-15 09:30:00'),"
                            + "(2, DATE '2026-06-20', TIME '18:45:10', TIMESTAMP '2026-06-20 18:45:10')");
            s.executeUpdate("INSERT INTO E VALUES (3, CURRENT_DATE, CURRENT_TIME, CURRENT_TIMESTAMP)");

            try (ResultSet rs = s.executeQuery("SELECT * FROM E WHERE DT = DATE '2026-01-15'")) {
                Assertions.assertEquals(List.of(1), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM E WHERE DT >= DATE '2026-06-01' ORDER BY ID")) {
                List<Integer> ids = readIds(rs);
                Assertions.assertTrue(ids.contains(2));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM E WHERE ID = 3")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(Date.valueOf(LocalDate.now()), rs.getDate(2));
            }
            s.executeUpdate("UPDATE E SET DT = DATE '2025-12-31' WHERE ID = 1");
            try (ResultSet rs = s.executeQuery("SELECT * FROM E WHERE DT = DATE '2025-12-31'")) {
                Assertions.assertEquals(List.of(1), readIds(rs));
            }
        }

        // Invalid date/time literal errors
        SqlSheetParser parser = new SqlSheetParser();
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * FROM E WHERE DT = DATE 'not-a-date'"));
        Assertions.assertThrows(
                SQLException.class, () -> parser.parse("SELECT * FROM E WHERE TM = TIME '99:99'"));
        Assertions.assertThrows(
                SQLException.class,
                () -> parser.parse("SELECT * FROM E WHERE TS = TIMESTAMP 'bad'"));
        Assertions.assertInstanceOf(
                Time.class,
                ((com.sqlsheet.parser.InsertIntoStatement) parser.parse("INSERT INTO E VALUES (TIME '12:00:00')"))
                        .getValues()
                        .get(0));
        Assertions.assertInstanceOf(
                Timestamp.class,
                ((com.sqlsheet.parser.InsertIntoStatement) parser
                        .parse("INSERT INTO E VALUES (TIMESTAMP '2026-01-01 12:00:00')"))
                        .getValues()
                        .get(0));
    }

    @Test
    void testIlikeAndNotIlikeInRegularAndStreamingModes() throws SQLException {
        String url = xlsxUrl("ilike.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (ID INT, NAME VARCHAR(32))");
            s.executeUpdate(
                    "INSERT INTO T VALUES (1, 'Alice'), (2, 'ALICE_2'), (3, 'bob'), (4, 'a%b')");

            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME ILIKE 'alice%' ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 2), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME NOT ILIKE 'alice%' ORDER BY ID")) {
                Assertions.assertEquals(List.of(3, 4), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME ILIKE 'A!%B' ESCAPE '!'")) {
                Assertions.assertEquals(List.of(4), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME LIKE 'alice%'")) {
                Assertions.assertEquals(List.of(), readIds(rs));
            }
        }

        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM T WHERE NAME ILIKE 'alice%'")) {
            Assertions.assertEquals(List.of(1, 2), readIds(rs));
        }
    }

    @Test
    void testColumnLessInsertIncludingPreparedStatementAndOdsStreaming() throws SQLException {
        String xlsx = xlsxUrl("nolist.xlsx");
        try (Connection c = DriverManager.getConnection(xlsx);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (ID INT, NAME VARCHAR(32))");
            Assertions.assertEquals(1, s.executeUpdate("INSERT INTO T VALUES (1, 'one')"));
            Assertions.assertEquals(
                    2, s.executeUpdate("INSERT INTO T VALUES (2, 'two'), (3, 'three')"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("INSERT INTO T VALUES (4)"));
            try (PreparedStatement ps = c.prepareStatement("INSERT INTO T VALUES (?, ?)")) {
                ps.setInt(1, 4);
                ps.setString(2, "four");
                Assertions.assertEquals(1, ps.executeUpdate());
            }
            try (ResultSet rs = s.executeQuery("SELECT * FROM T ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 2, 3, 4), readIds(rs));
            }
        }

        String ods = odsUrl("nolist_stream.ods");
        try (Connection c = DriverManager.getConnection(ods + "?writeStreaming=true");
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T (ID INT, NAME VARCHAR(32))");
            Assertions.assertEquals(
                    2, s.executeUpdate("INSERT INTO T VALUES (1, 'a'), (2, 'b')"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeUpdate("INSERT INTO T VALUES (3)"));
        }
        try (Connection c = DriverManager.getConnection(ods + "?readStreaming=true");
                Statement s = c.createStatement();
                ResultSet rs = s.executeQuery("SELECT * FROM T")) {
            Assertions.assertEquals(List.of(1, 2), readIds(rs));
        }
    }
}
