/*
 * Copyright 2012 sqlsheet.googlecode.com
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
package com.sqlsheet.stream;

import static com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL;
import static com.sqlsheet.XlsStatement.DEFAULT_HEADLINE;

import com.sqlsheet.AbstractXlsStatement;
import com.sqlsheet.XlsDriver;
import com.sqlsheet.parser.DeleteStatement;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.UpdateStatement;
import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.util.HashMap;
import java.util.Map;

/**
 * SqlSheet implementation of java.sql.Statement which uses steaming over XLS
 *
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsStreamStatement extends AbstractXlsStatement {

    private final XlsStreamConnection connection;
    private final Map<String, XlsStreamResultSet> sheet2rs = new HashMap<>();
    private final Map<String, StreamingRowResultSet> rowStream2rs = new HashMap<>();

    /** Creates a streaming statement bound to the given streaming connection. */
    public XlsStreamStatement(XlsStreamConnection c) {
        if (c == null) {
            throw new IllegalArgumentException();
        }
        this.connection = c;
    }

    @Override
    public Connection getConnection() throws SQLException {
        checkOpen();
        return connection;
    }

    @Override
    public void close() throws SQLException {
        closeCachedResultSets(sheet2rs);
        closeCachedResultSets(rowStream2rs);
    }

    @Override
    public boolean execute(String sql) throws SQLException {
        checkOpen();
        ResultSet rs = executeQuery(sql);
        if (isCloseOnCompletion()) {
            rs.close();
        }
        return false;
    }

    @Override
    public int executeUpdate(String sql) throws SQLException {
        checkOpen();
        ResultSet rs = executeQuery(sql);
        if (isCloseOnCompletion()) {
            rs.close();
        }
        return -1;
    }

    @Override
    public ResultSet executeQuery(String query) throws SQLException {
        checkOpen();
        ParsedStatement parsed = parse(query);
        if (parsed instanceof SelectStarStatement) {
            return doSelect((SelectStarStatement) parsed);
        } else if (parsed instanceof UpdateStatement || parsed instanceof DeleteStatement) {
            throw XlsDriver.notSupported();
        } else {
            throw new IllegalStateException(parsed.getClass().getName());
        }
    }

    /** Executes a parsed {@code SELECT *} statement in streaming mode. */
    protected ResultSet doSelect(SelectStarStatement sss) throws SQLException {
        if (!sss.getOrderBy().isEmpty() || sss.getWhere() != null) {
            throw XlsDriver.notSupported();
        }
        StreamingRowSource rowSource = connection.getRowSource();
        if (rowSource != null) {
            StreamingRowResultSet rs = rowStream2rs.get(sss.getTable());
            if (rs == null || rs.isClosed()) {
                rs = new StreamingRowResultSet(
                        rowSource,
                        sss.getTable(),
                        connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                        connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL));
                rs.setStatement(this);
                rowStream2rs.put(sss.getTable(), rs);
            }
            return rs;
        }
        return findOrCreateResultSetFor(sss.getTable());
    }

    private XlsStreamResultSet findOrCreateResultSetFor(String tableName) throws SQLException {
        return getOrCreateResultSet(
                sheet2rs,
                connection.getWorkBook(),
                tableName,
                connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL),
                XlsStreamResultSet::new);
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
    public int getResultSetHoldability() throws SQLException {
        throw nyi();
    }
}
