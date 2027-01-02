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

import java.math.BigDecimal;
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

/** Tests for {@code CAST(expr AS <type>)} across regular and streaming queries. */
class CastExpressionTest {

    @TempDir
    Path tempDir;

    private Path seedWorkbook() throws Exception {
        Path file = tempDir.resolve("cast.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, NUM_STR VARCHAR(32), DT_STR VARCHAR(32), BOOL_STR VARCHAR(16))");
            s.executeUpdate(
                    "INSERT INTO T(ID, NUM_STR, DT_STR, BOOL_STR) VALUES"
                            + " (1, '42', '2026-06-15', 'true'),"
                            + " (2, '3.5', '2026-06-20', '0'),"
                            + " (3, NULL, NULL, NULL)");
        }
        return file;
    }

    @Test
    void testCastAllSupportedTypesAndNulls() throws Exception {
        Path file = seedWorkbook();
        for (String suffix : new String[] {"", "?readStreaming=true"}) {
            try (Connection c = DriverManager.getConnection(
                    "jdbc:xls:" + file.toUri().toASCIIString() + suffix);
                    Statement s = c.createStatement();
                    ResultSet rs = s.executeQuery(
                            "SELECT CAST(ID AS VARCHAR) AS S_ID,"
                                    + " CAST(NUM_STR AS DOUBLE) AS D_VAL,"
                                    + " CAST(NUM_STR AS DECIMAL) AS DEC_VAL,"
                                    + " CAST(DT_STR AS DATE) AS DT_VAL,"
                                    + " CAST(BOOL_STR AS BOOLEAN) AS B_VAL,"
                                    + " CAST(NULL AS INT) AS N_INT"
                                    + " FROM T WHERE ID = 1")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("1.0", rs.getString("S_ID"));
                Assertions.assertEquals(42.0, ((Number) rs.getObject("D_VAL")).doubleValue(), 1e-9);
                Assertions.assertEquals(new BigDecimal("42"), rs.getObject("DEC_VAL"));
                Assertions.assertEquals(Date.valueOf("2026-06-15"), rs.getObject("DT_VAL"));
                Assertions.assertEquals(Boolean.TRUE, rs.getObject("B_VAL"));
                Assertions.assertNull(rs.getObject("N_INT"));
            }
        }
    }

    @Test
    void testCastIntegerBigIntAndErrors() throws Exception {
        Path file = seedWorkbook();
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT CAST('7' AS INT) AS I, CAST('9000000000' AS BIGINT) AS L,"
                            + " CAST(1 AS BOOLEAN) AS B1, CAST(0 AS BOOLEAN) AS B0,"
                            + " CAST(true AS BOOLEAN) AS BT, CAST('false' AS BOOLEAN) AS BF")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(7, rs.getObject("I"));
                Assertions.assertEquals(9000000000L, rs.getObject("L"));
                Assertions.assertEquals(Boolean.TRUE, rs.getObject("B1"));
                Assertions.assertEquals(Boolean.FALSE, rs.getObject("B0"));
                Assertions.assertEquals(Boolean.TRUE, rs.getObject("BT"));
                Assertions.assertEquals(Boolean.FALSE, rs.getObject("BF"));
            }

            // Filtering with CAST in WHERE
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID FROM T WHERE CAST(NUM_STR AS DOUBLE) > 10")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt("ID"));
                Assertions.assertFalse(rs.next());
            }

            // Null row propagates null
            try (ResultSet rs = s.executeQuery(
                    "SELECT CAST(NUM_STR AS INT) AS I FROM T WHERE ID = 3")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertNull(rs.getObject("I"));
            }

            // Invalid conversions & unsupported types
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT CAST('3.5' AS INT) FROM T")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT CAST('3.5' AS BIGINT) FROM T")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT CAST('maybe' AS BOOLEAN) FROM T")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT CAST('x' AS BLOB) FROM T"));
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT CAST('abc' AS DOUBLE) FROM T")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            try (ResultSet rs = s.executeQuery(
                    "SELECT CAST(true AS DOUBLE) AS BT_D, CAST(false AS DOUBLE) AS BF_D")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1.0, ((Number) rs.getObject("BT_D")).doubleValue(), 1e-9);
                Assertions.assertEquals(0.0, ((Number) rs.getObject("BF_D")).doubleValue(), 1e-9);
            }
            Assertions.assertThrows(
                    SQLException.class,
                    () -> com.sqlsheet.parser.WherePredicate.ValueExpr.cast(
                            com.sqlsheet.parser.WherePredicate.ValueExpr.operand("x", -1), null));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> com.sqlsheet.parser.WherePredicate.ValueExpr.cast(
                            com.sqlsheet.parser.WherePredicate.ValueExpr.operand("x", -1), "  "));
            try (ResultSet rs = s.executeQuery(
                    "SELECT CAST('2' AS CHAR) AS C, CAST('3' AS TEXT) AS TX,"
                            + " CAST('4' AS FLOAT) AS F, CAST('5' AS INTEGER) AS I,"
                            + " CAST('6' AS LONG) AS L, CAST('7.5' AS NUMERIC) AS N")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("2", rs.getString("C"));
                Assertions.assertEquals("3", rs.getString("TX"));
                Assertions.assertEquals(4.0, ((Number) rs.getObject("F")).doubleValue(), 1e-9);
                Assertions.assertEquals(5, rs.getObject("I"));
                Assertions.assertEquals(6L, rs.getObject("L"));
                Assertions.assertEquals(new BigDecimal("7.5"), rs.getObject("N"));
            }
        }
    }
}
