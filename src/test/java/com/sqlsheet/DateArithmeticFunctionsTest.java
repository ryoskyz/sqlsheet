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
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code DATEDIFF}, {@code DATE_ADD}, and {@code DATE_SUB}.
 */
class DateArithmeticFunctionsTest {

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

    @Test
    void testDateArithmeticAcrossFormatsAndStreaming() throws SQLException {
        for (String name : List.of("darith.xls", "darith.xlsx", "darith.ods")) {
            String url = fileUrl(name);
            try (Connection c = DriverManager.getConnection(url);
                    Statement s = c.createStatement()) {
                s.execute("CREATE TABLE EV (ID INT, D1 DATE, D2 DATE)");
                s.execute("INSERT INTO EV VALUES (1, DATE '2024-02-28', DATE '2024-03-01')");
                s.execute("INSERT INTO EV VALUES (2, NULL, DATE '2024-03-01')");
            }
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    try (ResultSet rs = s.executeQuery(
                            "SELECT DATEDIFF(D2, D1), DATEDIFF(D1, D2), "
                                    + "DATE_ADD(D1, 2), DATE_SUB(D2, 2), "
                                    + "DATE_ADD(D1, -1) FROM EV WHERE ID = 1")) {
                        Assertions.assertTrue(rs.next());
                        // 2024 is a leap year: 2024-02-28 -> 2024-02-29 -> 2024-03-01
                        Assertions.assertEquals(2L, rs.getLong(1));
                        Assertions.assertEquals(-2L, rs.getLong(2));
                        Assertions.assertEquals(Date.valueOf("2024-03-01"), rs.getObject(3));
                        Assertions.assertEquals(Date.valueOf("2024-02-28"), rs.getObject(4));
                        Assertions.assertEquals(Date.valueOf("2024-02-27"), rs.getObject(5));
                    }
                    try (ResultSet rs = s.executeQuery(
                            "SELECT DATEDIFF(D2, D1), DATEDIFF(D1, D2), "
                                    + "DATE_ADD(D1, 5), DATE_SUB(D2, NULL) FROM EV WHERE ID = 2")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertNull(rs.getObject(1));
                        Assertions.assertNull(rs.getObject(2));
                        Assertions.assertNull(rs.getObject(3));
                        Assertions.assertNull(rs.getObject(4));
                    }
                }
            }
        }
    }

    @Test
    void testDateArithmeticErrors() throws SQLException {
        String url = fileUrl("darith_err.xlsx");
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE EV (ID INT, D1 DATE)");
            s.execute("INSERT INTO EV VALUES (1, DATE '2026-01-10')");
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT DATEDIFF(D1) FROM EV"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT DATE_ADD(D1) FROM EV"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT DATE_SUB(D1) FROM EV"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT DATE_ADD(D1, 'abc') FROM EV")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT DATEDIFF('bad', D1) FROM EV")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
        }
    }
}
