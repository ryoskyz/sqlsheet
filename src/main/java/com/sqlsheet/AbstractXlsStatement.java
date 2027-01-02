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

import com.sqlsheet.parser.MetadataQueryStatement;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SqlSheetParser;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLWarning;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * Shared base class for workbook and streaming {@link java.sql.Statement} implementations.
 */
public abstract class AbstractXlsStatement implements UnsupportedStatement {

    private SqlSheetParser parser;
    private boolean closed;
    private boolean closeOnCompletion;
    private int maxRows;
    private int updateCount = -1;

    /** Executes {@code SHOW TABLES} or {@code DESCRIBE table_name} via {@link DatabaseMetaData}. */
    protected static ResultSet executeMetadataQuery(
            Connection connection, MetadataQueryStatement stmt) throws SQLException {
        DatabaseMetaData md = connection.getMetaData();
        if (stmt.getKind() == MetadataQueryStatement.Kind.SHOW_TABLES) {
            ResultSetImpl rs = new ResultSetImpl(new Object[] {"TABLE_NAME", String.class});
            try (ResultSet tables = md.getTables(null, null, "%", new String[] {"TABLE"})) {
                while (tables.next()) {
                    rs.addRow(tables.getString("TABLE_NAME"));
                }
            }
            return rs;
        }
        String target = stmt.getTable().replace("\"", "");
        ResultSetImpl rs = new ResultSetImpl(
                new Object[] {"COLUMN_NAME", String.class},
                new Object[] {"TYPE_NAME", String.class},
                new Object[] {"DATA_TYPE", Integer.class},
                new Object[] {"NULLABLE", Integer.class});
        int count = 0;
        try (ResultSet cols = md.getColumns(null, null, target, "%")) {
            while (cols.next()) {
                rs.addRow(
                        cols.getString("COLUMN_NAME"),
                        cols.getString("TYPE_NAME"),
                        cols.getInt("DATA_TYPE"),
                        cols.getInt("NULLABLE"));
                count++;
            }
        }
        if (count == 0) {
            throw new SQLException("Table not found: " + target);
        }
        return rs;
    }

    /** Creates a new open statement. */
    protected AbstractXlsStatement() {}

    /** Parses the given SQL string using this statement's cached parser. */
    protected ParsedStatement parse(String sql) throws SQLException {
        if (sql == null) {
            throw new IllegalArgumentException();
        }
        if (parser == null) {
            parser = new SqlSheetParser();
        }
        return parser.parse(sql);
    }

    /** Releases the cached parser and marks this statement as closed. */
    protected void markClosed() {
        parser = null;
        closed = true;
    }

    /** Throws an {@link SQLException} if this statement has already been closed. */
    protected void checkOpen() throws SQLException {
        if (closed) {
            throw new SQLException("Statement is closed.");
        }
    }

    /** Marks this statement closed and closes all cached result sets without re-entry. */
    protected <T extends AbstractXlsResultSet> void closeCachedResultSets(Map<String, T> cache)
            throws SQLException {
        markClosed();
        List<T> openResultSets = new ArrayList<>(cache.values());
        cache.clear();
        for (T resultSet : openResultSets) {
            resultSet.close();
        }
    }

    /** Factory creating a result set for a resolved worksheet and offsets. */
    @FunctionalInterface
    protected interface ResultSetFactory<T extends AbstractXlsResultSet> {
        /** Creates a result set for the given worksheet and header offsets. */
        T create(Sheet sheet, int headline, int firstCol) throws SQLException;
    }

    /** Looks up or creates a cached result set keyed by uppercase trimmed table name. */
    protected <T extends AbstractXlsResultSet> T getOrCreateResultSet(
            Map<String, T> cache,
            Workbook workbook,
            String tableName,
            int headline,
            int firstCol,
            ResultSetFactory<T> factory)
            throws SQLException {
        String sanitizedTableName = tableName.trim().toUpperCase(Locale.ROOT);
        T out = cache.get(sanitizedTableName);
        if (out == null || out.isClosed()) {
            Sheet sheet = XlsStatement.getSheetNamed(workbook, sanitizedTableName);
            out = factory.create(sheet, headline, firstCol);
            out.setStatement(this);
            cache.put(sanitizedTableName, out);
        }
        return out;
    }

    /** Creates an exception indicating that a JDBC operation is not implemented. */
    protected SQLException nyi() {
        return XlsDriver.notSupported();
    }

    /** Returns the effective row limit combining a SQL {@code LIMIT} and {@link #getMaxRows()}. */
    protected int effectiveLimit(int sqlLimit) {
        if (maxRows <= 0) {
            return sqlLimit;
        }
        return sqlLimit < 0 ? maxRows : Math.min(sqlLimit, maxRows);
    }

    /** Records the update count from the most recent statement execution ({@code -1} for queries). */
    protected void setLastUpdateCount(int count) {
        this.updateCount = count;
    }

    @Override
    public int getMaxRows() throws SQLException {
        checkOpen();
        return maxRows;
    }

    @Override
    public void setMaxRows(int max) throws SQLException {
        checkOpen();
        if (max < 0) {
            throw new SQLException("maxRows must not be negative: " + max);
        }
        this.maxRows = max;
    }

    @Override
    public int getUpdateCount() throws SQLException {
        checkOpen();
        return updateCount;
    }

    @Override
    public SQLWarning getWarnings() throws SQLException {
        checkOpen();
        return null;
    }

    @Override
    public void clearWarnings() throws SQLException {
        checkOpen();
    }

    @Override
    public boolean isClosed() throws SQLException {
        return closed;
    }

    @Override
    public void closeOnCompletion() throws SQLException {
        closeOnCompletion = true;
    }

    @Override
    public boolean isCloseOnCompletion() throws SQLException {
        return closeOnCompletion;
    }
}
