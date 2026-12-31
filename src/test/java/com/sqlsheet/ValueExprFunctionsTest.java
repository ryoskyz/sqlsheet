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
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code COALESCE}, {@code NULLIF}, {@code SUBSTRING}/{@code SUBSTR}, and custom {@code TRIM} chars. */
class ValueExprFunctionsTest {

    @TempDir
    Path tempDir;

    private Path createSampleWorkbook(String name) throws Exception {
        Path file = tempDir.resolve(name);
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, CODE VARCHAR(32), ALT VARCHAR(32), TAG VARCHAR(32))");
            s.executeUpdate(
                    "INSERT INTO T(ID, CODE, ALT, TAG) VALUES"
                            + " (1, 'xxABCyy', 'fallback1', 'alpha'),"
                            + " (2, NULL, 'fallback2', 'beta'),"
                            + " (3, '000', '000', 'gamma'),"
                            + " (4, NULL, NULL, 'delta')");
        }
        return file;
    }

    @Test
    void testCoalesceNullIfSubstringAndTrimChars() throws Exception {
        Path xlsx = createSampleWorkbook("funcs.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID,"
                            + " COALESCE(CODE, ALT, 'NONE') AS C,"
                            + " NULLIF(CODE, ALT) AS N,"
                            + " SUBSTRING(TAG, 2, 3) AS S3,"
                            + " SUBSTR(TAG, 3) AS S2,"
                            + " TRIM(BOTH 'xy' FROM CODE) AS TB,"
                            + " TRIM(LEADING 'x' FROM CODE) AS TL,"
                            + " TRIM(TRAILING 'y' FROM CODE) AS TR"
                            + " FROM T ORDER BY ID ASC")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt("ID"));
                Assertions.assertEquals("xxABCyy", rs.getString("C"));
                Assertions.assertEquals("xxABCyy", rs.getString("N"));
                Assertions.assertEquals("lph", rs.getString("S3"));
                Assertions.assertEquals("pha", rs.getString("S2"));
                Assertions.assertEquals("ABC", rs.getString("TB"));
                Assertions.assertEquals("ABCyy", rs.getString("TL"));
                Assertions.assertEquals("xxABC", rs.getString("TR"));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2, rs.getInt("ID"));
                Assertions.assertEquals("fallback2", rs.getString("C"));
                Assertions.assertNull(rs.getObject("N"));
                Assertions.assertEquals("eta", rs.getString("S3"));
                Assertions.assertEquals("ta", rs.getString("S2"));
                Assertions.assertNull(rs.getObject("TB"));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3, rs.getInt("ID"));
                Assertions.assertEquals("000", rs.getString("C"));
                Assertions.assertNull(rs.getObject("N"));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(4, rs.getInt("ID"));
                Assertions.assertEquals("NONE", rs.getString("C"));
                Assertions.assertNull(rs.getObject("N"));
                Assertions.assertFalse(rs.next());
            }

            try (ResultSet rs = s.executeQuery(
                    "SELECT ID FROM T WHERE TRIM('xy' FROM CODE) = 'ABC' AND SUBSTRING(TAG, 1, 2) = 'al'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt(1));
                Assertions.assertFalse(rs.next());
            }

            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT ID FROM T WHERE COALESCE(CODE, ?) = ?")) {
                ps.setString(1, "default");
                ps.setString(2, "default");
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2, rs.getInt(1));
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(4, rs.getInt(1));
                    Assertions.assertFalse(rs.next());
                }
            }

            // Streaming mode compatibility
            try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                    Statement ss = sc.createStatement();
                    ResultSet rs = ss.executeQuery(
                            "SELECT ID, COALESCE(CODE, 'MISSING') AS C, SUBSTRING(TAG, 1, 3) AS S FROM T WHERE ID <= 2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("xxABCyy", rs.getString("C"));
                Assertions.assertEquals("alp", rs.getString("S"));
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("MISSING", rs.getString("C"));
                Assertions.assertEquals("bet", rs.getString("S"));
                Assertions.assertFalse(rs.next());
            }

            // Count over NULLIF returns only non-null rows (row 1 only; row 3 equals ALT -> NULL)
            try (ResultSet rs = s.executeQuery("SELECT COUNT(NULLIF(CODE, ALT)) FROM T")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1L, rs.getLong(1));
            }
        }
    }

    @Test
    void testEdgeCasesAndErrors() throws Exception {
        Path xlsx = createSampleWorkbook("funcs_edge.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + xlsx.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            // start <= 0 and start beyond length
            try (ResultSet rs = s.executeQuery(
                    "SELECT SUBSTRING(TAG, 0, 2) AS S0, SUBSTRING(TAG, 99, 2) AS S99,"
                            + " SUBSTRING(CODE, 1, 2) AS SN, TRIM('x' FROM NULL) AS TN"
                            + " FROM T WHERE ID = 2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("b", rs.getString("S0"));
                Assertions.assertEquals("", rs.getString("S99"));
                Assertions.assertNull(rs.getObject("SN"));
                Assertions.assertNull(rs.getObject("TN"));
            }

            // Negative length / non-numeric start / bad arity
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs =
                                s.executeQuery("SELECT SUBSTRING(TAG, 1, -1) FROM T")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs =
                                s.executeQuery("SELECT SUBSTRING(TAG, 'bad', 2) FROM T")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT SUBSTRING(TAG) FROM T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT NULLIF(TAG) FROM T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT COALESCE() FROM T"));
        }

        // Direct ValueExpr null/edge coverage
        WherePredicate.ValueExpr nullIfExpr = WherePredicate.ValueExpr.nullIf(
                WherePredicate.ValueExpr.operand("a", -1),
                WherePredicate.ValueExpr.operand(null, -1));
        Assertions.assertEquals("a", nullIfExpr.evaluate(k -> null, List.of()));
        WherePredicate.ValueExpr trimNullChars = WherePredicate.ValueExpr.trimChars(
                WherePredicate.ValueExpr.operand("abc", -1),
                WherePredicate.ValueExpr.operand(null, -1),
                WherePredicate.TrimMode.BOTH);
        Assertions.assertNull(trimNullChars.evaluate(k -> null, List.of()));
    }
}
