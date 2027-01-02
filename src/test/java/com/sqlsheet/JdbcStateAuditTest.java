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

/** Tests for {@link Connection#isValid(int)} and {@link ResultSet} cursor state consistency. */
class JdbcStateAuditTest {

    @TempDir
    Path tempDir;

    @Test
    void testIsValidAndCursorStates() throws Exception {
        Path file = tempDir.resolve("state_audit.xlsx");
        String url = "jdbc:xls:" + file.toUri().toASCIIString();
        try (Connection c = DriverManager.getConnection(url);
                Statement s = c.createStatement()) {
            s.executeUpdate("CREATE TABLE T(ID INT, NAME VARCHAR(16))");
            s.executeUpdate("INSERT INTO T(ID, NAME) VALUES (1, 'a'), (2, 'b')");
        }

        Connection c = DriverManager.getConnection(url);
        Assertions.assertTrue(c.isValid(0));
        SQLException negEx = Assertions.assertThrows(SQLException.class, () -> c.isValid(-1));
        Assertions.assertEquals(XlsDriver.SQLSTATE_INVALID_PARAMETER, negEx.getSQLState());

        // ProjectedResultSet checks closed state
        ResultSet prs;
        try (Statement s = c.createStatement()) {
            prs = s.executeQuery("SELECT ID FROM T");
            Assertions.assertTrue(prs.isBeforeFirst());
            Assertions.assertFalse(prs.isAfterLast());
            Assertions.assertTrue(prs.next());
            Assertions.assertTrue(prs.isFirst());
            Assertions.assertFalse(prs.isLast());
            Assertions.assertTrue(prs.next());
            Assertions.assertTrue(prs.isLast());
            Assertions.assertFalse(prs.next());
            Assertions.assertTrue(prs.isAfterLast());
            prs.close();
            Assertions.assertThrows(SQLException.class, prs::isBeforeFirst);
            Assertions.assertThrows(SQLException.class, prs::isAfterLast);
            Assertions.assertThrows(SQLException.class, prs::isFirst);
            Assertions.assertThrows(SQLException.class, prs::isLast);
        }
        c.close();
        Assertions.assertFalse(c.isValid(0));

        // Streaming cursor states
        try (Connection sc = DriverManager.getConnection(url + "?readStreaming=true");
                Statement ss = sc.createStatement()) {
            ResultSet srs = ss.executeQuery("SELECT * FROM T");
            Assertions.assertTrue(srs.isBeforeFirst());
            Assertions.assertFalse(srs.isFirst());
            Assertions.assertFalse(srs.isLast());
            Assertions.assertFalse(srs.isAfterLast());

            Assertions.assertTrue(srs.next());
            Assertions.assertFalse(srs.isBeforeFirst());
            Assertions.assertTrue(srs.isFirst());
            Assertions.assertFalse(srs.isLast());
            Assertions.assertFalse(srs.isAfterLast());

            Assertions.assertTrue(srs.next());
            Assertions.assertFalse(srs.isFirst());
            Assertions.assertTrue(srs.isLast());
            Assertions.assertFalse(srs.isAfterLast());

            Assertions.assertFalse(srs.next());
            Assertions.assertFalse(srs.isBeforeFirst());
            Assertions.assertFalse(srs.isFirst());
            Assertions.assertFalse(srs.isLast());
            Assertions.assertTrue(srs.isAfterLast());

            srs.close();
            Assertions.assertThrows(SQLException.class, srs::isBeforeFirst);
            Assertions.assertThrows(SQLException.class, srs::isAfterLast);
            Assertions.assertThrows(SQLException.class, srs::isFirst);
            Assertions.assertThrows(SQLException.class, srs::isLast);
        }

        // StreamingRowResultSet (.ods readStreaming=true) cursor states
        Path odsFile = tempDir.resolve("state_audit.ods");
        String odsUrl = "jdbc:ods:" + odsFile.toUri().toASCIIString();
        try (Connection oc = DriverManager.getConnection(odsUrl);
                Statement os = oc.createStatement()) {
            os.executeUpdate("CREATE TABLE T(ID INT, NAME VARCHAR(16))");
            os.executeUpdate("INSERT INTO T(ID, NAME) VALUES (1, 'a'), (2, 'b')");
        }
        try (Connection sc = DriverManager.getConnection(odsUrl + "?readStreaming=true");
                Statement ss = sc.createStatement();
                ResultSet srs = ss.executeQuery("SELECT * FROM T")) {
            Assertions.assertTrue(srs.isBeforeFirst());
            Assertions.assertFalse(srs.isFirst());
            Assertions.assertFalse(srs.isLast());
            Assertions.assertFalse(srs.isAfterLast());
            Assertions.assertTrue(srs.next());
            Assertions.assertFalse(srs.isBeforeFirst());
            Assertions.assertTrue(srs.isFirst());
            Assertions.assertFalse(srs.isLast());
            Assertions.assertTrue(srs.next());
            Assertions.assertTrue(srs.isLast());
            Assertions.assertFalse(srs.next());
            Assertions.assertTrue(srs.isAfterLast());
        }
    }
}
