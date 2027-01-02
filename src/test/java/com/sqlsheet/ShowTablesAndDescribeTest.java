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
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Tests for {@code SHOW TABLES} and {@code DESCRIBE table_name} / {@code DESC table_name}. */
class ShowTablesAndDescribeTest {

    @TempDir
    Path tempDir;

    private Path seedWorkbook() throws Exception {
        Path file = tempDir.resolve("show_desc.xlsx");
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE ALPHA(ID INT, NAME VARCHAR(32))");
            s.executeUpdate("INSERT INTO ALPHA(ID, NAME) VALUES (1, 'one')");
            s.executeUpdate("CREATE TABLE BETA(FLAG BOOLEAN)");
            s.executeUpdate("INSERT INTO BETA(FLAG) VALUES (TRUE)");
        }
        return file;
    }

    @Test
    void testShowTablesAndDescribeRegularAndStreaming() throws Exception {
        Path file = seedWorkbook();
        for (String suffix : new String[] {"", "?readStreaming=true"}) {
            try (Connection c = DriverManager.getConnection(
                    "jdbc:xls:" + file.toUri().toASCIIString() + suffix);
                    Statement s = c.createStatement()) {
                List<String> tables = new ArrayList<>();
                try (ResultSet rs = s.executeQuery("SHOW TABLES;")) {
                    while (rs.next()) {
                        tables.add(rs.getString("TABLE_NAME"));
                    }
                }
                Assertions.assertEquals(List.of("ALPHA", "BETA"), tables);

                for (String sql : new String[] {"DESCRIBE ALPHA", "DESC ALPHA;"}) {
                    List<String> cols = new ArrayList<>();
                    try (ResultSet rs = s.executeQuery(sql)) {
                        while (rs.next()) {
                            cols.add(rs.getString("COLUMN_NAME"));
                        }
                    }
                    Assertions.assertEquals(List.of("ID", "NAME"), cols);
                }

                Assertions.assertThrows(
                        SQLException.class, () -> s.executeQuery("DESCRIBE NO_SUCH_TABLE"));
            }
        }
    }

    @Test
    void testShowTablesAndDescribeErrors() throws Exception {
        Path file = tempDir.resolve("show_ws.xlsx");
        try (Connection c = DriverManager.getConnection(
                "jdbc:xls:" + file.toUri().toASCIIString() + "?writeStreaming=true");
                Statement s = c.createStatement()) {
            SQLException ex = Assertions.assertThrows(
                    SQLException.class, () -> s.executeQuery("SHOW TABLES"));
            Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, ex.getSQLState());
        }
        try (Connection c = DriverManager.getConnection("jdbc:xls:" + file.toUri().toASCIIString());
                Statement s = c.createStatement()) {
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("DESCRIBE   "));
            Assertions.assertThrows(SQLException.class, () -> s.executeQuery("DESC   "));
            com.sqlsheet.parser.MetadataQueryStatement showStmt =
                    (com.sqlsheet.parser.MetadataQueryStatement) new com.sqlsheet.parser.SqlSheetParser()
                            .parse("SHOW TABLES");
            Assertions.assertEquals(
                    com.sqlsheet.parser.MetadataQueryStatement.Kind.SHOW_TABLES,
                    showStmt.getKind());
            Assertions.assertNull(showStmt.getTable());
        }
    }
}
