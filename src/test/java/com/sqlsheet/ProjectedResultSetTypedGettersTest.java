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

/** Tests typed JDBC getters on computed columns in {@link ProjectedResultSet}. */
class ProjectedResultSetTypedGettersTest {

    @TempDir
    Path tempDir;

    @Test
    void testTypedGettersAndNullsOnComputedColumns() throws Exception {
        Path file = tempDir.resolve("proj_getters.xlsx");
        String url = "jdbc:xls:" + file.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, DT VARCHAR(32), FLAG VARCHAR(16))");
            s.executeUpdate(
                    "INSERT INTO T(ID, DT, FLAG) VALUES"
                            + " (10, '2026-08-05', 'true'),"
                            + " (NULL, NULL, NULL)");
        }

        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT ID + 5 AS ADD_NUM,"
                            + " CAST(DT AS DATE) AS DT_VAL,"
                            + " CAST(FLAG AS BOOLEAN) AS B_VAL,"
                            + " CAST('12.5' AS DECIMAL) AS DEC_VAL"
                            + " FROM T ORDER BY ID NULLS LAST")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals((byte) 15, rs.getByte("ADD_NUM"));
                Assertions.assertEquals((short) 15, rs.getShort("ADD_NUM"));
                Assertions.assertEquals(15, rs.getInt("ADD_NUM"));
                Assertions.assertEquals(15L, rs.getLong("ADD_NUM"));
                Assertions.assertEquals(15f, rs.getFloat("ADD_NUM"), 1e-5);
                Assertions.assertEquals(15.0, rs.getDouble("ADD_NUM"), 1e-9);
                Assertions.assertEquals(0, new BigDecimal("15").compareTo(rs.getBigDecimal("ADD_NUM")));
                Assertions.assertEquals(Date.valueOf("2026-08-05"), rs.getDate("DT_VAL"));
                Assertions.assertNotNull(rs.getTimestamp("DT_VAL"));
                Assertions.assertTrue(rs.getBoolean("B_VAL"));
                Assertions.assertEquals(0, new BigDecimal("12.5").compareTo(rs.getBigDecimal("DEC_VAL")));
                Assertions.assertFalse(rs.wasNull());

                // Null row preserves wasNull() and returns default primitives / null objects
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals((byte) 0, rs.getByte("ADD_NUM"));
                Assertions.assertTrue(rs.wasNull());
                Assertions.assertEquals((short) 0, rs.getShort("ADD_NUM"));
                Assertions.assertEquals(0f, rs.getFloat("ADD_NUM"), 1e-5);
                Assertions.assertEquals(0d, rs.getDouble("ADD_NUM"), 1e-9);
                Assertions.assertNull(rs.getBigDecimal("ADD_NUM"));
                Assertions.assertNull(rs.getDate("DT_VAL"));
                Assertions.assertNull(rs.getTimestamp("DT_VAL"));
                Assertions.assertFalse(rs.getBoolean("B_VAL"));
                Assertions.assertTrue(rs.wasNull());
            }

            Assertions.assertThrows(
                    SQLException.class,
                    () -> GroupedAggregateResultSet.coerceBigDecimal("not-a-number"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> GroupedAggregateResultSet.coerceDate("not-a-date"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> GroupedAggregateResultSet.coerceTimestamp("not-a-ts"));
        }
    }
}
