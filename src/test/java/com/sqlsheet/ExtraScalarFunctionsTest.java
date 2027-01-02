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

/** Tests for {@code EXTRACT}, {@code DATE_FORMAT}, {@code SPLIT_PART}, {@code CHAR_LENGTH}, and {@code POSITION}. */
class ExtraScalarFunctionsTest {

    @TempDir
    Path tempDir;

    private Path seedWorkbook() throws Exception {
        Path file = tempDir.resolve("extra_funcs.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, DT VARCHAR(32), TXT VARCHAR(64))");
            s.executeUpdate(
                    "INSERT INTO T(ID, DT, TXT) VALUES"
                            + " (1, '2026-07-19', 'a.b.c'),"
                            + " (2, NULL, NULL)");
        }
        return file;
    }

    @Test
    void testExtraScalarFunctionsRegularAndStreaming() throws Exception {
        Path file = seedWorkbook();
        for (String suffix : new String[] {"", "?readStreaming=true"}) {
            try (Connection c = DriverManager.getConnection(
                    "jdbc:xls:" + file.toUri().toASCIIString() + suffix);
                    Statement s = c.createStatement()) {
                try (ResultSet rs = s.executeQuery(
                        "SELECT EXTRACT(YEAR FROM DT) AS Y,"
                                + " EXTRACT(MONTH FROM DT) AS M,"
                                + " EXTRACT(DAY FROM DT) AS D,"
                                + " DATE_FORMAT(DT, 'yyyy/MM/dd') AS DF,"
                                + " SPLIT_PART(TXT, '.', 2) AS SP2,"
                                + " SPLIT_PART(TXT, '.', 5) AS SP5,"
                                + " CHAR_LENGTH(TXT) AS CL,"
                                + " POSITION('b' IN TXT) AS POS"
                                + " FROM T WHERE ID = 1")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2026L, ((Number) rs.getObject("Y")).longValue());
                    Assertions.assertEquals(7L, ((Number) rs.getObject("M")).longValue());
                    Assertions.assertEquals(19L, ((Number) rs.getObject("D")).longValue());
                    Assertions.assertEquals("2026/07/19", rs.getString("DF"));
                    Assertions.assertEquals("b", rs.getString("SP2"));
                    Assertions.assertEquals("", rs.getString("SP5"));
                    Assertions.assertEquals(5L, ((Number) rs.getObject("CL")).longValue());
                    Assertions.assertEquals(3L, ((Number) rs.getObject("POS")).longValue());
                }

                // Null propagation
                try (ResultSet rs = s.executeQuery(
                        "SELECT EXTRACT(YEAR FROM DT) AS Y,"
                                + " DATE_FORMAT(DT, 'yyyy') AS DF,"
                                + " SPLIT_PART(TXT, '.', 1) AS SP,"
                                + " CHAR_LENGTH(TXT) AS CL,"
                                + " POSITION('b' IN TXT) AS POS"
                                + " FROM T WHERE ID = 2")) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertNull(rs.getObject("Y"));
                    Assertions.assertNull(rs.getObject("DF"));
                    Assertions.assertNull(rs.getObject("SP"));
                    Assertions.assertNull(rs.getObject("CL"));
                    Assertions.assertNull(rs.getObject("POS"));
                }
            }
        }
    }

    @Test
    void testExtraScalarFunctionErrors() throws Exception {
        Path file = seedWorkbook();
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT EXTRACT(HOUR FROM DT) FROM T"));
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT DATE_FORMAT(DT, 'VVV') FROM T WHERE ID = 1")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
            Assertions.assertThrows(SQLException.class, () -> {
                try (ResultSet rs = s.executeQuery("SELECT SPLIT_PART(TXT, '.', 0) FROM T WHERE ID = 1")) {
                    rs.next();
                    rs.getObject(1);
                }
            });
        }
    }
}
