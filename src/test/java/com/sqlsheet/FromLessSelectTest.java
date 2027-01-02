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
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code FROM}-less constant-expression {@code SELECT} queries.
 */
class FromLessSelectTest {

    @TempDir
    Path tempDir;

    @BeforeAll
    static void registerDriver() throws ClassNotFoundException {
        Class.forName("com.sqlsheet.XlsDriver");
    }

    @Test
    void testFromLessSelectRegularAndStreaming() throws SQLException {
        Path xlsx = tempDir.resolve("fromless.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.execute("CREATE TABLE T (ID INT)");
        }

        for (String target : List.of(url, url + "?readStreaming=true")) {
            try (Connection c = DriverManager.getConnection(target);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery(
                        "SELECT 1 + 2 AS SUM_VAL, UPPER('abc') AS UP, "
                                + "CASE WHEN 5 > 3 THEN 'yes' ELSE 'no' END AS COND, "
                                + "CURRENT_DATE AS TODAY, NULL AS EMPTY_VAL")) {
                    ResultSetMetaData md = rs.getMetaData();
                    Assertions.assertEquals(5, md.getColumnCount());
                    Assertions.assertEquals("SUM_VAL", md.getColumnLabel(1));
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(3L, rs.getLong(1));
                    Assertions.assertEquals("ABC", rs.getString(2));
                    Assertions.assertEquals("yes", rs.getString(3));
                    Assertions.assertNotNull(rs.getDate(4));
                    Assertions.assertNull(rs.getObject(5));
                    Assertions.assertFalse(rs.next());
                }

                try (PreparedStatement ps = c.prepareStatement("SELECT ? + 10 AS RES")) {
                    ps.setInt(1, 5);
                    try (ResultSet rs = ps.executeQuery()) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertEquals(15L, rs.getLong(1));
                    }
                }

                Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT *"));
                Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT A"));
                Assertions.assertThrows(SQLException.class, () -> s.executeQuery("SELECT COUNT(*)"));
                Assertions.assertThrows(
                        SQLException.class, () -> s.executeQuery("SELECT 1 WHERE 1 = 1"));
                Assertions.assertThrows(
                        SQLException.class, () -> s.executeQuery("SELECT 1 INTO NEW_T"));
            }
        }
    }
}
