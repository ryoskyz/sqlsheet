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

import java.nio.file.Path;
import java.sql.Connection;
import java.sql.Date;
import java.sql.DriverManager;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code LTRIM}, {@code RTRIM}, {@code INITCAP}, {@code SPACE}, {@code ASCII}, {@code CHR}, date/math fns.
 */
class ScalarFunctionsBatch3Test {

    @TempDir
    Path tempDir;

    private Path seedWorkbook() throws Exception {
        Path file = tempDir.resolve("batch3.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, TXT VARCHAR(64), DT VARCHAR(32), N DOUBLE)");
            s.executeUpdate(
                    "INSERT INTO T(ID, TXT, DT, N) VALUES"
                            + " (1, '  hello WORLD  ', '2026-02-14', 100),"
                            + " (2, NULL, NULL, NULL)");
        }
        return file;
    }

    @Test
    void testBatch3FunctionsRegularAndStreaming() throws Exception {
        Path file = seedWorkbook();
        for (String suffix : new String[] {"", "?readStreaming=true"}) {
            try (Connection c = DriverManager.getConnection(
                    "jdbc:xls:" + file.toUri().toASCIIString() + suffix);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery(
                        "SELECT LTRIM(TXT) AS LT, RTRIM(TXT) AS RT,"
                                + " INITCAP('hello world_test') AS IC,"
                                + " SPACE(3) AS SP, ASCII('A') AS AC, ASCII('') AS AC0,"
                                + " CHR(65) AS CH,"
                                + " DAYOFWEEK(DT) AS DOW, DAYOFYEAR(DT) AS DOY,"
                                + " LAST_DAY(DT) AS LD,"
                                + " DATE_TRUNC('year', DT) AS TY,"
                                + " DATE_TRUNC('month', DT) AS TM,"
                                + " DATE_TRUNC('day', DT) AS TD,"
                                + " LN(1) AS LN1, LOG(1) AS L1, LOG(10, N) AS L10, EXP(0) AS E0"
                                + " FROM T WHERE ID = 1")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals("hello WORLD  ", rs.getString("LT"));
                    Assertions.assertEquals("  hello WORLD", rs.getString("RT"));
                    Assertions.assertEquals("Hello World_Test", rs.getString("IC"));
                    Assertions.assertEquals("   ", rs.getString("SP"));
                    Assertions.assertEquals(65L, ((Number) rs.getObject("AC")).longValue());
                    Assertions.assertEquals(0L, ((Number) rs.getObject("AC0")).longValue());
                    Assertions.assertEquals("A", rs.getString("CH"));
                    Assertions.assertEquals(7L, ((Number) rs.getObject("DOW")).longValue());
                    Assertions.assertEquals(45L, ((Number) rs.getObject("DOY")).longValue());
                    Assertions.assertEquals(Date.valueOf("2026-02-28"), rs.getObject("LD"));
                    Assertions.assertEquals(Date.valueOf("2026-01-01"), rs.getObject("TY"));
                    Assertions.assertEquals(Date.valueOf("2026-02-01"), rs.getObject("TM"));
                    Assertions.assertEquals(Date.valueOf("2026-02-14"), rs.getObject("TD"));
                    Assertions.assertEquals(0.0, ((Number) rs.getObject("LN1")).doubleValue(), 1e-9);
                    Assertions.assertEquals(0.0, ((Number) rs.getObject("L1")).doubleValue(), 1e-9);
                    Assertions.assertEquals(2.0, ((Number) rs.getObject("L10")).doubleValue(), 1e-9);
                    Assertions.assertEquals(1.0, ((Number) rs.getObject("E0")).doubleValue(), 1e-9);
                }

                // Null propagation
                try (ResultSet rs = s.executeQuery(
                        "SELECT INITCAP(TXT) AS IC, SPACE(N) AS SP, ASCII(TXT) AS AC,"
                                + " CHR(N) AS CH, DAYOFWEEK(DT) AS DOW, LAST_DAY(DT) AS LD,"
                                + " DATE_TRUNC('month', DT) AS TM, LN(N) AS LN1,"
                                + " LOG(N) AS L1, LOG(10, N) AS L2, EXP(N) AS E0"
                                + " FROM T WHERE ID = 2")) {
                    Assertions.assertTrue(rs.next());
                    for (int i = 1; i <= 11; i++) {
                        Assertions.assertNull(rs.getObject(i));
                    }
                }
            }
        }
    }

    @Test
    void testBatch3FunctionErrors() throws Exception {
        Path file = seedWorkbook();
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            for (String q : new String[] {
                    "SELECT SPACE(-1) FROM T WHERE ID = 1",
                    "SELECT CHR(-1) FROM T WHERE ID = 1",
                    "SELECT DATE_TRUNC('week', DT) FROM T WHERE ID = 1",
                    "SELECT LN(0) FROM T WHERE ID = 1",
                    "SELECT LOG(0) FROM T WHERE ID = 1",
                    "SELECT LOG(1, 10) FROM T WHERE ID = 1"
            }) {
                Assertions.assertThrows(SQLException.class, () -> {
                    try (ResultSet rs = s.executeQuery(q)) {
                        rs.next();
                        rs.getObject(1);
                    }
                });
            }
        }
    }
}
