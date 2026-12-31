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
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code UPPER}, {@code LOWER}, {@code TRIM}, and {@code IS [NOT] TRUE / FALSE} in {@code WHERE} clauses.
 */
class WhereFunctionsAndBooleanTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    private String fileUrl(String name) {
        String path = tempDir.resolve(name).toUri().toASCIIString();
        return name.toLowerCase(Locale.ROOT).endsWith(".ods")
                ? "jdbc:ods:" + path
                : "jdbc:xls:" + path;
    }

    private List<Integer> readIds(ResultSet rs) throws SQLException {
        List<Integer> ids = new ArrayList<>();
        while (rs.next()) {
            ids.add(rs.getInt("ID"));
        }
        return ids;
    }

    private void seedTable(String url) throws SQLException {
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT, NAME VARCHAR(40), ALT VARCHAR(40), ACTIVE BOOLEAN)");
            s.execute("INSERT INTO T VALUES (1, '  Alice  ', 'alice', true)");
            s.execute("INSERT INTO T VALUES (2, 'Bob', 'BOB', false)");
            s.execute("INSERT INTO T VALUES (3, '  carol', 'other', NULL)");
            s.execute("INSERT INTO T VALUES (4, 'dave  ', 'Dave', true)");
            s.execute("INSERT INTO T VALUES (5, NULL, NULL, false)");
        }
    }

    @Test
    void testStringFunctionsAndIsBooleanRegularAndStreaming() throws SQLException {
        for (String name : List.of("wf.xls", "wf.xlsx", "wf.ods")) {
            String url = fileUrl(name);
            seedTable(url);
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    Assertions.assertEquals(
                            List.of(1),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE UPPER(TRIM(NAME)) = 'ALICE'")));
                    Assertions.assertEquals(
                            List.of(2),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE LOWER(NAME) = 'bob'")));
                    Assertions.assertEquals(
                            List.of(3),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE TRIM(LEADING FROM NAME) = 'carol'")));
                    Assertions.assertEquals(
                            List.of(4),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE TRIM(TRAILING FROM NAME) = 'dave'")));
                    Assertions.assertEquals(
                            List.of(1),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE TRIM(BOTH FROM NAME) = 'Alice'")));
                    Assertions.assertEquals(
                            List.of(1, 2, 4),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE UPPER(TRIM(NAME)) = UPPER(ALT)")));
                    Assertions.assertEquals(
                            List.of(1, 3),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE LOWER(TRIM(NAME)) LIKE '%l%'")));
                    Assertions.assertEquals(
                            List.of(2, 4),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE UPPER(TRIM(NAME)) IN ('BOB', 'DAVE')")));
                    Assertions.assertEquals(
                            List.of(1, 2, 3),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE LOWER(TRIM(NAME)) BETWEEN 'a' AND 'cz'")));
                    Assertions.assertEquals(
                            List.of(5),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE UPPER(NAME) IS NULL")));
                    Assertions.assertEquals(
                            List.of(1, 2, 3, 4),
                            readIds(s.executeQuery(
                                    "SELECT ID FROM T WHERE LOWER(TRIM(NAME)) IS NOT NULL")));

                    // SQL 3-valued logic for IS [NOT] TRUE / FALSE
                    Assertions.assertEquals(
                            List.of(1, 4),
                            readIds(s.executeQuery("SELECT ID FROM T WHERE ACTIVE IS TRUE")));
                    Assertions.assertEquals(
                            List.of(2, 5),
                            readIds(s.executeQuery("SELECT ID FROM T WHERE ACTIVE IS FALSE")));
                    Assertions.assertEquals(
                            List.of(2, 3, 5),
                            readIds(s.executeQuery("SELECT ID FROM T WHERE ACTIVE IS NOT TRUE")));
                    Assertions.assertEquals(
                            List.of(1, 3, 4),
                            readIds(s.executeQuery("SELECT ID FROM T WHERE ACTIVE IS NOT FALSE")));

                    // Parameterized function comparison
                    try (PreparedStatement ps = c.prepareStatement(
                            "SELECT ID FROM T WHERE UPPER(TRIM((NAME))) = UPPER(?)")) {
                        ps.setString(1, "bob");
                        try (ResultSet rs = ps.executeQuery()) {
                            Assertions.assertEquals(List.of(2), readIds(rs));
                        }
                    }
                }
            }
        }
    }

    @Test
    void testUpdateDeleteAndRejections() throws SQLException {
        String url = fileUrl("wf_mut.xlsx");
        seedTable(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            Assertions.assertEquals(
                    1,
                    s.executeUpdate(
                            "UPDATE T SET ALT = 'UPDATED' WHERE UPPER(TRIM(NAME)) = 'ALICE'"));
            Assertions.assertEquals(
                    2, s.executeUpdate("DELETE FROM T WHERE ACTIVE IS FALSE"));
            try (ResultSet rs = s.executeQuery("SELECT ID FROM T ORDER BY ID")) {
                Assertions.assertEquals(List.of(1, 3, 4), readIds(rs));
            }
            try (ResultSet rs = s.executeQuery("SELECT ALT FROM T WHERE ID = 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("UPDATED", rs.getString(1));
            }

            // Unsupported functions & invalid TRIM syntax
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ID FROM T WHERE SUBSTRING(NAME, 1, 1) = 'a'"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ID FROM T WHERE UPPER(NAME, 'en') = 'BOB'"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ID FROM T WHERE TRIM('x' FROM NAME) = 'Bob'"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ID FROM T WHERE UPPER(DISTINCT NAME) = 'BOB'"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ID FROM T WHERE UPPER(*) = 'BOB'"));
        }

        // Direct WherePredicate helper overloads and ValueExpr metadata
        WherePredicate.ValueExpr colExpr = WherePredicate.ValueExpr.column("NAME");
        Assertions.assertEquals(java.util.Set.of("NAME"), colExpr.getReferencedColumns());
        WherePredicate nullPred = WherePredicate.isNull("NAME", false);
        Assertions.assertTrue(nullPred.evaluate(c -> null, List.of()));
        Assertions.assertFalse(nullPred.evaluate(c -> "Alice", List.of()));
        WherePredicate betweenPred = WherePredicate.between("ID", 2, -1, 4, -1, false);
        Assertions.assertTrue(betweenPred.evaluate(c -> 3, List.of()));
        Assertions.assertFalse(betweenPred.evaluate(c -> 1, List.of()));
        WherePredicate isBoolPred = WherePredicate.isBoolean(colExpr, true, false);
        Assertions.assertFalse(isBoolPred.evaluate(c -> "not-a-bool", List.of()));
        Assertions.assertTrue(isBoolPred.evaluate(c -> Boolean.TRUE, List.of()));
    }
}
