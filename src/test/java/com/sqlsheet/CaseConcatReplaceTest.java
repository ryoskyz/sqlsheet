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
import java.sql.SQLException;
import java.sql.Statement;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code CASE WHEN}, {@code CONCAT}, and {@code REPLACE} scalar expressions. */
class CaseConcatReplaceTest {

    @TempDir
    Path tempDir;

    private Path createSampleWorkbook(String name) throws Exception {
        Path file = tempDir.resolve(name);
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, CODE VARCHAR(16), SCORE DOUBLE, NOTE VARCHAR(32))");
            s.executeUpdate(
                    "INSERT INTO T(ID, CODE, SCORE, NOTE) VALUES"
                            + " (1, 'A', 90.0, 'foo-bar'),"
                            + " (2, 'B', 70.0, 'baz-bar'),"
                            + " (3, NULL, 40.0, NULL)");
        }
        return file;
    }

    @Test
    void testCaseConcatAndReplaceAcrossClausesAndStreaming() throws Exception {
        Path xlsx = createSampleWorkbook("expr.xlsx");
        String url = "jdbc:xls:" + xlsx.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            String sql = "SELECT ID,"
                    + " CASE WHEN SCORE >= 80 THEN 'HIGH' WHEN SCORE >= 60 THEN 'MID' ELSE 'LOW' END AS TIER,"
                    + " CASE CODE WHEN 'A' THEN 'Alpha' WHEN 'B' THEN 'Beta' END AS LABEL,"
                    + " CONCAT(CODE, ':', NOTE) AS JOINED,"
                    + " REPLACE(NOTE, 'bar', 'qux') AS REPL"
                    + " FROM T"
                    + " ORDER BY CASE WHEN SCORE >= 80 THEN 1 WHEN SCORE >= 60 THEN 2 ELSE 3 END ASC";
            try (ResultSet rs = s.executeQuery(sql)) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt("ID"));
                Assertions.assertEquals("HIGH", rs.getString("TIER"));
                Assertions.assertEquals("Alpha", rs.getString("LABEL"));
                Assertions.assertEquals("A:foo-bar", rs.getString("JOINED"));
                Assertions.assertEquals("foo-qux", rs.getString("REPL"));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(2, rs.getInt("ID"));
                Assertions.assertEquals("MID", rs.getString("TIER"));
                Assertions.assertEquals("Beta", rs.getString("LABEL"));
                Assertions.assertEquals("B:baz-bar", rs.getString("JOINED"));
                Assertions.assertEquals("baz-qux", rs.getString("REPL"));

                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(3, rs.getInt("ID"));
                Assertions.assertEquals("LOW", rs.getString("TIER"));
                Assertions.assertNull(rs.getObject("LABEL"));
                Assertions.assertEquals(":", rs.getString("JOINED"));
                Assertions.assertNull(rs.getObject("REPL"));
                Assertions.assertFalse(rs.next());
            }

            // WHERE + PreparedStatement + aggregate integration
            try (PreparedStatement ps = c.prepareStatement(
                    "SELECT COUNT(*) FROM T WHERE CASE WHEN SCORE >= ? THEN 'OK' ELSE 'NO' END = 'OK'")) {
                ps.setDouble(1, 70.0);
                try (ResultSet rs = ps.executeQuery()) {
                    Assertions.assertTrue(rs.next());
                    Assertions.assertEquals(2L, rs.getLong(1));
                }
            }

            // Streaming mode compatibility
            try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                    Statement ss = sc.createStatement();
                    ResultSet rs = ss.executeQuery(
                            "SELECT ID, CONCAT(CODE, '!') AS C, REPLACE(NOTE, '-', '_') AS R,"
                                    + " CASE WHEN SCORE >= 80 THEN 'H' ELSE 'L' END AS G"
                                    + " FROM T WHERE REPLACE(NOTE, 'bar', 'x') = 'foo-x'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals(1, rs.getInt("ID"));
                Assertions.assertEquals("A!", rs.getString("C"));
                Assertions.assertEquals("foo_bar", rs.getString("R"));
                Assertions.assertEquals("H", rs.getString("G"));
                Assertions.assertFalse(rs.next());
            }

            // Error cases
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT REPLACE(NOTE, 'a') FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT CONCAT() FROM T"));
        }
    }
}
