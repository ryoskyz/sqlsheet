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

import com.sqlsheet.parser.WherePredicate;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.sql.Timestamp;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code YEAR}/{@code MONTH}/{@code DAY}, {@code GREATEST}/{@code LEAST}, {@code MOD}/{@code POWER}/{@code
 * SQRT}/{@code SIGN}, {@code LPAD}/{@code RPAD}/{@code REPEAT}/{@code REVERSE}/{@code INSTR}/{@code LOCATE}.
 */
class ExtendedScalarFunctionsTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.endsWith(".ods") ? "jdbc:ods:" + path : "jdbc:xls:" + path;
    }

    private void seed(String url) throws SQLException {
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, N DOUBLE, TXT VARCHAR(40), DT DATE)");
            s.execute("INSERT INTO T VALUES (1, 16.0, 'hello', DATE '2026-07-19')");
            s.execute("INSERT INTO T VALUES (2, -9.0, 'abc', DATE '2025-12-01')");
            s.execute("INSERT INTO T VALUES (3, 0.0, NULL, NULL)");
        }
    }

    @Test
    void testDateNumericAndStringFunctionsAcrossFormatsAndStreaming() throws SQLException {
        for (String name : List.of("ext.xls", "ext.xlsx", "ext.ods")) {
            String url = fileUrl(name);
            seed(url);
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    try (ResultSet rs = s.executeQuery(
                            "SELECT YEAR(DT), MONTH(DT), DAY(DT), DAYOFMONTH(DT), "
                                    + "GREATEST(N, 5, 20, NULL), LEAST(N, 5, 20, NULL), "
                                    + "MOD(17, 5), POWER(2, 4), SQRT(N), SIGN(N), "
                                    + "LPAD(TXT, 8, '*'), RPAD(TXT, 8, '-'), LPAD(TXT, 7), "
                                    + "LPAD(TXT, 3, '*'), LPAD(TXT, 8, ''), "
                                    + "REPEAT('ab', 3), REVERSE(TXT), "
                                    + "INSTR(TXT, 'll'), LOCATE('ll', TXT), INSTR(TXT, 'zz') "
                                    + "FROM T WHERE ID = 1")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertEquals(2026L, rs.getObject(1));
                        Assertions.assertEquals(7L, rs.getObject(2));
                        Assertions.assertEquals(19L, rs.getObject(3));
                        Assertions.assertEquals(19L, rs.getObject(4));
                        Assertions.assertEquals(20L, rs.getObject(5));
                        Assertions.assertEquals(5L, rs.getObject(6));
                        Assertions.assertEquals(2L, rs.getObject(7));
                        Assertions.assertEquals(16.0, ((Number) rs.getObject(8)).doubleValue(), 1e-9);
                        Assertions.assertEquals(4.0, ((Number) rs.getObject(9)).doubleValue(), 1e-9);
                        Assertions.assertEquals(1L, rs.getObject(10));
                        Assertions.assertEquals("***hello", rs.getObject(11));
                        Assertions.assertEquals("hello---", rs.getObject(12));
                        Assertions.assertEquals("  hello", rs.getObject(13));
                        Assertions.assertEquals("he" + "l", rs.getObject(14));
                        Assertions.assertEquals("hello", rs.getObject(15));
                        Assertions.assertEquals("ababab", rs.getObject(16));
                        Assertions.assertEquals("olleh", rs.getObject(17));
                        Assertions.assertEquals(3L, rs.getObject(18));
                        Assertions.assertEquals(3L, rs.getObject(19));
                        Assertions.assertEquals(0L, rs.getObject(20));
                    }
                }
            }
        }
    }

    @Test
    void testNullsDirectTypesAndErrorCases() throws SQLException {
        String url = fileUrl("ext_err.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT YEAR(DT), GREATEST(NULL, NULL), LEAST(NULL, NULL), "
                            + "POWER(NULL, 2), POWER(2, NULL), SQRT(NULL), SIGN(NULL), "
                            + "SIGN(N), REPEAT(NULL, 2), REPEAT('x', NULL), "
                            + "LPAD(TXT, 4), LPAD('a', 4, NULL), INSTR(TXT, 'a'), INSTR('a', NULL), "
                            + "YEAR('2026-05-09 14:30:00'), YEAR('2026-05-09') "
                            + "FROM T WHERE ID = 3")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject(1));
                Assertions.assertNull(rs.getObject(2));
                Assertions.assertNull(rs.getObject(3));
                Assertions.assertNull(rs.getObject(4));
                Assertions.assertNull(rs.getObject(5));
                Assertions.assertNull(rs.getObject(6));
                Assertions.assertNull(rs.getObject(7));
                Assertions.assertEquals(0L, rs.getObject(8));
                Assertions.assertNull(rs.getObject(9));
                Assertions.assertNull(rs.getObject(10));
                Assertions.assertNull(rs.getObject(11));
                Assertions.assertNull(rs.getObject(12));
                Assertions.assertNull(rs.getObject(13));
                Assertions.assertNull(rs.getObject(14));
                Assertions.assertEquals(2026L, rs.getObject(15));
                Assertions.assertEquals(2026L, rs.getObject(16));
            }

            // SIGN negative
            try (ResultSet rs = s.executeQuery("SELECT SIGN(N) FROM T WHERE ID = 2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(-1L, rs.getObject(1));
            }

            // Error cases
            assertLazySqlError(s, "SELECT SQRT(N) FROM T WHERE ID = 2");
            assertLazySqlError(s, "SELECT REPEAT('a', -1) FROM T WHERE ID = 1");
            assertLazySqlError(s, "SELECT REPEAT('abcdefgh', 200000) FROM T WHERE ID = 1");
            assertLazySqlError(s, "SELECT LPAD('a', -1) FROM T WHERE ID = 1");
            assertLazySqlError(s, "SELECT RPAD('a', 2000000) FROM T WHERE ID = 1");
            assertLazySqlError(s, "SELECT YEAR('not-a-date') FROM T WHERE ID = 1");
            assertLazySqlError(s, "SELECT MONTH(123) FROM T WHERE ID = 1");

            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT MOD(1) FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT LPAD('a') FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT RPAD('a', 2, 'x', 'y') FROM T"));
        }

        // Direct Timestamp and java.util.Date handling
        Timestamp ts = Timestamp.valueOf("2024-03-14 09:26:53");
        WherePredicate.ValueExpr yTs =
                WherePredicate.ValueExpr.datePart(WherePredicate.ValueExpr.operand(ts, -1), "YEAR");
        Assertions.assertEquals(2024L, yTs.evaluate(col -> null, List.of()));

        java.util.Date utilDate = new java.util.Date(Date.valueOf("2023-11-05").getTime());
        WherePredicate.ValueExpr mUtil = WherePredicate.ValueExpr.datePart(
                WherePredicate.ValueExpr.operand(utilDate, -1), "MONTH");
        Assertions.assertEquals(11L, mUtil.evaluate(col -> null, List.of()));
    }

    private static void assertLazySqlError(Statement s, String sql) {
        Assertions.assertThrows(
                SQLException.class,
                () -> {
                    try (ResultSet rs = s.executeQuery(sql)) {
                        rs.next();
                        rs.getObject(1);
                    }
                });
    }
}
