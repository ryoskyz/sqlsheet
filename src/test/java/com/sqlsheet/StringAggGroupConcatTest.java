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
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.Statement;
import java.sql.Types;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Tests for {@code STRING_AGG} and {@code GROUP_CONCAT} aggregate functions.
 */
class StringAggGroupConcatTest {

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
            s.execute("CREATE TABLE T (GRP VARCHAR(10), TAG VARCHAR(20))");
            s.execute("INSERT INTO T VALUES ('A', 'red')");
            s.execute("INSERT INTO T VALUES ('A', NULL)");
            s.execute("INSERT INTO T VALUES ('A', 'blue')");
            s.execute("INSERT INTO T VALUES ('A', 'red')");
            s.execute("INSERT INTO T VALUES ('B', 'green')");
        }
    }

    @Test
    void testStringAggAndGroupConcatAcrossFormatsAndStreaming() throws SQLException {
        for (String name : List.of("sagg.xls", "sagg.xlsx", "sagg.ods")) {
            String url = fileUrl(name);
            seed(url);
            for (String target : List.of(url, url + "?readStreaming=true")) {
                try (Connection c = DriverManager.getConnection(target);
                        Statement s = c.createStatement()) {
                    try (ResultSet rs = s.executeQuery(
                            "SELECT STRING_AGG(TAG, ' | ') AS SA, GROUP_CONCAT(TAG) AS GC, "
                                    + "GROUP_CONCAT(TAG, ';') AS GC2, STRING_AGG(TAG, NULL) AS NS "
                                    + "FROM T WHERE GRP = 'A'")) {
                        ResultSetMetaData md = rs.getMetaData();
                        Assertions.assertEquals(Types.VARCHAR, md.getColumnType(1));
                        Assertions.assertEquals("SA", md.getColumnLabel(1));
                        Assertions.assertTrue(rs.next());
                        Assertions.assertEquals("red | blue | red", rs.getString(1));
                        Assertions.assertEquals("red,blue,red", rs.getString(2));
                        Assertions.assertEquals("red;blue;red", rs.getString(3));
                        Assertions.assertNull(rs.getObject(4));
                    }

                    // All-null / no matching rows returns null
                    try (ResultSet rs = s.executeQuery(
                            "SELECT STRING_AGG(TAG, ','), GROUP_CONCAT(TAG) FROM T WHERE GRP = 'Z'")) {
                        Assertions.assertTrue(rs.next());
                        Assertions.assertNull(rs.getObject(1));
                        Assertions.assertNull(rs.getObject(2));
                    }
                }
            }
        }
    }

    @Test
    void testDistinctStreamingRejectionAndArityErrors() throws SQLException {
        String url = fileUrl("sagg_d.xlsx");
        seed(url);
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            try (ResultSet rs = s.executeQuery(
                    "SELECT STRING_AGG(DISTINCT TAG, ', '), GROUP_CONCAT(DISTINCT TAG) FROM T WHERE GRP = 'A'")) {
                Assertions.assertTrue(rs.next());
                Assertions.assertEquals("red, blue", rs.getString(1));
                Assertions.assertEquals("red,blue", rs.getString(2));
            }
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT STRING_AGG(TAG) FROM T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT STRING_AGG(TAG, ',', 'x') FROM T"));
            Assertions.assertThrows(
                    SQLException.class,
                    () -> s.executeQuery("SELECT GROUP_CONCAT(TAG, ',', 'x') FROM T"));
            Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SELECT STRING_AGG(*) FROM T"));
        }

        // Streaming rejects DISTINCT
        try (Connection c = DriverManager.getConnection(url + "?readStreaming=true");
                Statement s = c.createStatement()) {
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT STRING_AGG(DISTINCT TAG, ',') FROM T"));
            Assertions.assertThrows(
                    SQLFeatureNotSupportedException.class,
                    () -> s.executeQuery("SELECT GROUP_CONCAT(DISTINCT TAG) FROM T"));
        }
    }
}
