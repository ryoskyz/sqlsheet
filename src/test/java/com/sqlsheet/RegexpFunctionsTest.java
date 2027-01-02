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
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Statement;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code REGEXP_LIKE} and {@code REGEXP_REPLACE}. */
class RegexpFunctionsTest {

    @TempDir
    Path tempDir;

    private Path seedWorkbook() throws Exception {
        Path file = tempDir.resolve("regexp.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, TXT VARCHAR(64))");
            s.executeUpdate(
                    "INSERT INTO T(ID, TXT) VALUES"
                            + " (1, 'order-123  ok'),"
                            + " (2, 'alpha-beta'),"
                            + " (3, NULL)");
        }
        return file;
    }

    @Test
    void testRegexpLikeAndReplaceRegularAndStreaming() throws Exception {
        Path file = seedWorkbook();
        for (String suffix : new String[] {"", "?readStreaming=true"}) {
            try (Connection c = DriverManager.getConnection(
                    "jdbc:xls:" + file.toUri().toASCIIString() + suffix);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery(
                        "SELECT ID, REGEXP_LIKE(TXT, '\\d+') AS HAS_NUM,"
                                + " REGEXP_REPLACE(TXT, '\\s+', ' ') AS CLEANED"
                                + " FROM T WHERE REGEXP_LIKE(TXT, '^order')")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(1, rs.getInt("ID"));
                    Assertions.assertEquals(Boolean.TRUE, rs.getObject("HAS_NUM"));
                    Assertions.assertEquals("order-123 ok", rs.getString("CLEANED"));
                    Assertions.assertFalse(rs.next());
                }

                // Null propagation
                try (ResultSet rs = s.executeQuery(
                        "SELECT REGEXP_LIKE(TXT, 'a') AS L,"
                                + " REGEXP_REPLACE(TXT, 'a', 'b') AS R"
                                + " FROM T WHERE ID = 3")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertNull(rs.getObject("L"));
                    Assertions.assertNull(rs.getObject("R"));
                }
            }
        }
    }

    @Test
    void testRegexpInvalidPatternThrows() throws Exception {
        Path file = seedWorkbook();
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT REGEXP_LIKE(TXT, '[') FROM T WHERE ID = 1")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs =
                        s.executeQuery("SELECT REGEXP_REPLACE(TXT, '[', 'x') FROM T WHERE ID = 1")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
        }
    }
}
