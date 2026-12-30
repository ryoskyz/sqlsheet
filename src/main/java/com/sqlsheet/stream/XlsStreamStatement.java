/*
 * Copyright 2012 sqlsheet.googlecode.com
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet.stream;

import com.sqlsheet.XlsDriver;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.SqlSheetParser;
import org.apache.poi.ss.usermodel.Sheet;

import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.sql.SQLWarning;
import java.sql.Statement;
import java.util.HashMap;
import java.util.Locale;
import java.util.Map;

import static com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL;
import static com.sqlsheet.XlsStatement.DEFAULT_HEADLINE;
import static com.sqlsheet.XlsStatement.getSheetNamed;

/**
 * SqlSheet implementation of java.sql.Statement which uses steaming over XLS
 *
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsStreamStatement implements Statement {

    private final XlsStreamConnection connection;
    private final Map<String, XlsStreamResultSet> sheet2rs = new HashMap<>();
    private SqlSheetParser parser;
    private boolean closeOneCompletion = false;
    private boolean closed = false;

    /** Creates a streaming statement bound to the given streaming connection. */
    public XlsStreamStatement(XlsStreamConnection c) {
        if (c == null) {
            throw new IllegalArgumentException();
        }
        this.connection = c;
    }

    @Override
    public Connection getConnection() throws SQLException {
        return connection;
    }

    @Override
    public void close() throws SQLException {
        sheet2rs.clear();
        parser = null;
        closed = true;
    }

    @Override
    public boolean execute(String sql) throws SQLException {
        ResultSet rs = executeQuery(sql);
        if (closeOneCompletion) {
            rs.close();
        }
        return false;
    }

    @Override
    public int executeUpdate(String sql) throws SQLException {
        ResultSet rs = executeQuery(sql);
        if (closeOneCompletion) {
            rs.close();
        }
        return -1;
    }

    @Override
    public ResultSet executeQuery(String query) throws SQLException {
        ParsedStatement parsed = parse(query);
        if (parsed instanceof SelectStarStatement) {
            return doSelect((SelectStarStatement) parsed);
        } else {
            throw new IllegalStateException(parsed.getClass().getName());
        }
    }

    /** Parses the given SQL string using the statement's cached parser. */
    protected ParsedStatement parse(String sql) throws SQLException {
        if (sql == null) {
            throw new IllegalArgumentException();
        }
        if (parser == null) {
            parser = new SqlSheetParser();
        }
        return parser.parse(sql);
    }

    /** Executes a parsed {@code SELECT *} statement in streaming mode. */
    protected ResultSet doSelect(SelectStarStatement sss) throws SQLException {
        XlsStreamResultSet out = findOrCreateResultSetFor(sss.getTable());
        out.statement = this;
        return out;
    }

    private XlsStreamResultSet findOrCreateResultSetFor(String tableName) throws SQLException {
        String sanitizedTableName = tableName.trim().toUpperCase(Locale.ROOT);
        XlsStreamResultSet out = sheet2rs.get(sanitizedTableName);
        if (out == null) {
            Sheet sheet = getSheetNamed(connection.getWorkBook(), sanitizedTableName);
            out =
                    new XlsStreamResultSet(
                            sheet,
                            connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                            connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL));
            out.statement = this;
            sheet2rs.put(sanitizedTableName, out);
        }
        return out;
    }

    @Override
    public void setEscapeProcessing(boolean p0) throws SQLException {
        throw nyi();
    }

    @Override
    public void setCursorName(String p0) throws SQLException {
        throw nyi();
    }

    @Override
    public int getMaxFieldSize() throws SQLException {
        throw nyi();
    }

    @Override
    public void setMaxFieldSize(int p0) throws SQLException {
        throw nyi();
    }

    @Override
    public int getMaxRows() throws SQLException {
        throw nyi();
    }

    @Override
    public void setMaxRows(int p0) throws SQLException {
        throw nyi();
    }

    @Override
    public int getQueryTimeout() throws SQLException {
        throw nyi();
    }

    @Override
    public void setQueryTimeout(int p0) throws SQLException {
        throw nyi();
    }

    @Override
    public SQLWarning getWarnings() throws SQLException {
        throw nyi();
    }

    @Override
    public ResultSet getResultSet() throws SQLException {
        throw nyi();
    }

    @Override
    public int getUpdateCount() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean getMoreResults() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean getMoreResults(int current) throws SQLException {
        throw nyi();
    }

    @Override
    public int getFetchDirection() throws SQLException {
        throw nyi();
    }

    @Override
    public void setFetchDirection(int p0) throws SQLException {
        throw nyi();
    }

    @Override
    public int getFetchSize() throws SQLException {
        throw nyi();
    }

    @Override
    public void setFetchSize(int p0) throws SQLException {
        throw nyi();
    }

    @Override
    public int getResultSetConcurrency() throws SQLException {
        throw nyi();
    }

    @Override
    public int getResultSetType() throws SQLException {
        throw nyi();
    }

    @Override
    public void cancel() throws SQLException {
        throw nyi();
    }

    @Override
    public void clearWarnings() throws SQLException {
        throw nyi();
    }

    @Override
    public void addBatch(String p0) throws SQLException {
        throw nyi();
    }

    @Override
    public void clearBatch() throws SQLException {
        throw nyi();
    }

    @Override
    public int[] executeBatch() throws SQLException {
        throw nyi();
    }

    @Override
    public ResultSet getGeneratedKeys() throws SQLException {
        throw nyi();
    }

    @Override
    public int executeUpdate(String sql, int autoGeneratedKeys) throws SQLException {
        throw nyi();
    }

    @Override
    public int executeUpdate(String sql, int[] columnIndexes) throws SQLException {
        throw nyi();
    }

    @Override
    public int executeUpdate(String sql, String[] columnNames) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean execute(String sql, int autoGeneratedKeys) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean execute(String sql, int[] columnIndexes) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean execute(String sql, String[] columnNames) throws SQLException {
        throw nyi();
    }

    @Override
    public int getResultSetHoldability() throws SQLException {
        throw nyi();
    }

    /** Creates an exception indicating that a JDBC operation is not implemented. */
    protected SQLException nyi() {
        return new SQLFeatureNotSupportedException("Not implemented yet.");
    }

    @Override
    public boolean isClosed() throws SQLException {
        return closed;
    }

    @Override
    public boolean isPoolable() throws SQLException {
        return false;
    }

    @Override
    public void setPoolable(boolean poolable) throws SQLException {
        // nothing
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        return false;
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        return null;
    }

    @Override
    public void closeOnCompletion() throws SQLException {
        closeOneCompletion = true;
    }

    @Override
    public boolean isCloseOnCompletion() throws SQLException {
        return closeOneCompletion;
    }
}
