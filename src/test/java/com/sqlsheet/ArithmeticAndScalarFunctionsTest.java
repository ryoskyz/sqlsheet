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
import java.math.BigDecimal;
import java.nio.file.Path;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for arithmetic expressions, {@code SELECT} literals, and numeric/string scalar functions.
 */
class ArithmeticAndScalarFunctionsTest {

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
            s.execute("CREATE TABLE ITEMS (ID INT, PRICE DOUBLE, QTY INT, TAG VARCHAR(40))");
            s.execute("INSERT INTO ITEMS VALUES (1, 10.5, 2, 'alpha')");
            s.execute("INSERT INTO ITEMS VALUES (2, -3.25, 4, 'beta')");
            s.execute("INSERT INTO ITEMS VALUES (3, 0.0, 5, NULL)");
            s.execute("INSERT INTO ITEMS VALUES (4, NULL, 3, 'gamma')");
        }
    }

    @Test
    void testArithmeticAndLiteralsAcrossFormatsAndStreaming() throws SQLException {
        for (String name : List.of("arith.xls", "arith.xlsx", "arith.ods")) {
            String url = fileUrl(name);
            seed(url);
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    try (ResultSet rs = s.executeQuery(
                            "SELECT ID, PRICE * QTY AS TOTAL, QTY + 3 AS PLUS3, QTY - 1 AS MINUS1, "
                                    + "QTY / 2 AS HALF, QTY % 2 AS REM, -QTY AS NEG_Q, +QTY AS POS_Q, "
                                    + "42 AS LIT_INT, 'ok' AS LIT_STR, TRUE AS LIT_BOOL, NULL AS LIT_NULL "
                                    + "FROM ITEMS WHERE ID = 1")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertEquals(21.0, ((Number) rs.getObject(2)).doubleValue(), 1e-9);
                        Assertions.assertEquals(5.0, ((Number) rs.getObject(3)).doubleValue(), 1e-9);
                        Assertions.assertEquals(1.0, ((Number) rs.getObject(4)).doubleValue(), 1e-9);
                        Assertions.assertEquals(1.0, ((Number) rs.getObject(5)).doubleValue(), 1e-9);
                        Assertions.assertEquals(0.0, ((Number) rs.getObject(6)).doubleValue(), 1e-9);
                        Assertions.assertEquals(-2.0, ((Number) rs.getObject(7)).doubleValue(), 1e-9);
                        Assertions.assertEquals(2.0, ((Number) rs.getObject(8)).doubleValue(), 1e-9);
                        Assertions.assertEquals(42L, rs.getObject(9));
                        Assertions.assertEquals("ok", rs.getObject(10));
                        Assertions.assertEquals(Boolean.TRUE, rs.getObject(11));
                        Assertions.assertNull(rs.getObject(12));
                        Assertions.assertFalse(rs.next());
                    }

                    // Null propagation in arithmetic
                    try (ResultSet rs = s.executeQuery(
                            "SELECT PRICE + 1, -PRICE, (QTY + 1) * 2 FROM ITEMS WHERE ID = 4")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertNull(rs.getObject(1));
                        Assertions.assertNull(rs.getObject(2));
                        Assertions.assertEquals(8.0, ((Number) rs.getObject(3)).doubleValue(), 1e-9);
                    }

                    // Aggregate over arithmetic expression
                    try (ResultSet rs = s.executeQuery("SELECT SUM(PRICE * QTY) FROM ITEMS")) {
                        Assertions.assertTrue(rs.next());
                        // 10.5*2 + (-3.25)*4 + 0*5 = 21 - 13 + 0 = 8.0
                        Assertions.assertEquals(8.0, rs.getDouble(1), 1e-9);
                    }

                    // Parameterized literal in SELECT and WHERE
                    try (PreparedStatement ps = c.prepareStatement(
                            "SELECT ID, ? AS PARAM_V, PRICE + ? AS ADJ FROM ITEMS WHERE QTY = ?")) {
                        ps.setString(1, "tag");
                        ps.setDouble(2, 1.5);
                        ps.setInt(3, 2);
                        try (ResultSet rs = ps.executeQuery()) {
                            Assertions.assertTrue(rs.next());
                            Assertions.assertEquals("tag", rs.getObject(2));
                            Assertions.assertEquals(
                                    12.0, ((Number) rs.getObject(3)).doubleValue(), 1e-9);
                        }
                    }
                }
            }
        }
    }

    @Test
    void testNumericAndStringFunctions() throws SQLException {
        String url = fileUrl("funcs.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT ABS(PRICE), ROUND(PRICE), ROUND(PRICE, 1), ROUND(123, -1), "
                            + "CEIL(PRICE), CEILING(PRICE), FLOOR(PRICE), "
                            + "CONCAT_WS('-', 'x', TAG, NULL, 'z'), CONCAT_WS(NULL, 'a', 'b'), "
                            + "LEFT(TAG, 2), RIGHT(TAG, 2), LEFT(TAG, 99), RIGHT(TAG, 99), "
                            + "IFNULL(TAG, 'none') "
                            + "FROM ITEMS WHERE ID = 2")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3.25, ((Number) rs.getObject(1)).doubleValue(), 1e-9);
                Assertions.assertEquals(-3.0, ((Number) rs.getObject(2)).doubleValue(), 1e-9);
                Assertions.assertEquals(-3.3, ((Number) rs.getObject(3)).doubleValue(), 1e-9);
                Assertions.assertEquals(120.0, ((Number) rs.getObject(4)).doubleValue(), 1e-9);
                Assertions.assertEquals(-3.0, ((Number) rs.getObject(5)).doubleValue(), 1e-9);
                Assertions.assertEquals(-3.0, ((Number) rs.getObject(6)).doubleValue(), 1e-9);
                Assertions.assertEquals(-4.0, ((Number) rs.getObject(7)).doubleValue(), 1e-9);
                Assertions.assertEquals("x-beta-z", rs.getObject(8));
                Assertions.assertNull(rs.getObject(9));
                Assertions.assertEquals("be", rs.getObject(10));
                Assertions.assertEquals("ta", rs.getObject(11));
                Assertions.assertEquals("beta", rs.getObject(12));
                Assertions.assertEquals("beta", rs.getObject(13));
                Assertions.assertEquals("beta", rs.getObject(14));
            }

            // Null rows & IFNULL fallback & CONCAT_WS all-null args
            try (ResultSet rs = s.executeQuery(
                    "SELECT ABS(PRICE), ROUND(PRICE), ROUND(1.23, NULL), CEIL(PRICE), FLOOR(PRICE), "
                            + "CONCAT_WS(',', NULL, NULL), ROUND(5) "
                            + "FROM ITEMS WHERE ID = 4")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject(1));
                Assertions.assertNull(rs.getObject(2));
                Assertions.assertNull(rs.getObject(3));
                Assertions.assertNull(rs.getObject(4));
                Assertions.assertNull(rs.getObject(5));
                Assertions.assertEquals("", rs.getObject(6));
                Assertions.assertEquals(5L, rs.getObject(7));
            }
            try (ResultSet rs = s.executeQuery(
                    "SELECT LEFT(TAG, 2), RIGHT(TAG, 2), IFNULL(TAG, 'missing') "
                            + "FROM ITEMS WHERE ID = 3")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject(1));
                Assertions.assertNull(rs.getObject(2));
                Assertions.assertEquals("missing", rs.getObject(3));
            }

            // ORDER BY arithmetic expression
            List<Integer> ids = new ArrayList<>();
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID FROM ITEMS WHERE PRICE IS NOT NULL ORDER BY ABS(PRICE) DESC")) {
                while (rs.next()) {
                    ids.add(rs.getInt(1));
                }
            }
            Assertions.assertEquals(List.of(1, 2, 3), ids);

            // WHERE using arithmetic and functions
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID FROM ITEMS WHERE PRICE * QTY < 0 AND LEFT(TAG, 1) = 'b'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2, rs.getInt(1));
                Assertions.assertFalse(rs.next());
            }
        }
    }

    @Test
    void testErrorsAndBoundaryCases() throws SQLException {
        String url = fileUrl("err.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT QTY / 0 FROM ITEMS WHERE ID = 1")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT QTY % 0 FROM ITEMS WHERE ID = 1")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT LEFT(TAG, -1) FROM ITEMS WHERE ID = 1")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT RIGHT(TAG, -2) FROM ITEMS WHERE ID = 1")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT TAG + 1 FROM ITEMS WHERE ID = 1")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT CONCAT_WS(',') FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT IFNULL(TAG) FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT LEFT(TAG) FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT RIGHT(TAG) FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT ROUND(PRICE, 1, 2) FROM ITEMS"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> {
                        try (ResultSet rs = s.executeQuery("SELECT LEFT(TAG, 'x') FROM ITEMS")) {
                            rs.next();
                            rs.getObject(1);
                        }
                    });
        }

        // Direct ValueExpr tests for exact integral ops, overflow fallback, BigDecimal, and precision
        WherePredicate.ValueExpr addInt = WherePredicate.ValueExpr.arithmetic(
                WherePredicate.ValueExpr.operand(Long.MAX_VALUE, -1),
                WherePredicate.ArithOp.ADD,
                WherePredicate.ValueExpr.operand(1L, -1));
        Assertions.assertInstanceOf(
                Double.class, addInt.evaluate(col -> null, List.of()));

        WherePredicate.ValueExpr addSmall = WherePredicate.ValueExpr.arithmetic(
                WherePredicate.ValueExpr.operand(10L, -1),
                WherePredicate.ArithOp.ADD,
                WherePredicate.ValueExpr.operand(5L, -1));
        Assertions.assertEquals(15L, addSmall.evaluate(col -> null, List.of()));

        WherePredicate.ValueExpr modInt = WherePredicate.ValueExpr.arithmetic(
                WherePredicate.ValueExpr.operand(10L, -1),
                WherePredicate.ArithOp.MOD,
                WherePredicate.ValueExpr.operand(3L, -1));
        Assertions.assertEquals(1L, modInt.evaluate(col -> null, List.of()));

        WherePredicate.ValueExpr exactDec = WherePredicate.ValueExpr.arithmetic(
                WherePredicate.ValueExpr.operand(new BigDecimal("0.1"), -1),
                WherePredicate.ArithOp.ADD,
                WherePredicate.ValueExpr.operand(new BigDecimal("0.2"), -1));
        Assertions.assertEquals(0.3, ((Number) exactDec.evaluate(col -> null, List.of())).doubleValue(), 0.0);

        WherePredicate.ValueExpr negInt = WherePredicate.ValueExpr.negate(
                WherePredicate.ValueExpr.operand(7L, -1));
        Assertions.assertEquals(-7L, negInt.evaluate(col -> null, List.of()));

        WherePredicate.ValueExpr absInt = WherePredicate.ValueExpr.abs(
                WherePredicate.ValueExpr.operand(-7L, -1));
        Assertions.assertEquals(7L, absInt.evaluate(col -> null, List.of()));
    }
}
