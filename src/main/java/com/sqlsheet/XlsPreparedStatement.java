/*
 * Copyright 2012 pcal.net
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

import com.sqlsheet.parser.AlterTableStatement;
import com.sqlsheet.parser.CreateTableStatement;
import com.sqlsheet.parser.DeleteStatement;
import com.sqlsheet.parser.InsertIntoStatement;
import com.sqlsheet.parser.JdbcParameter;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.TruncateTableStatement;
import com.sqlsheet.parser.UpdateStatement;
import java.sql.ParameterMetaData;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.logging.Level;
import java.util.logging.Logger;

/**
 * SqlSheet implementation of {@link java.sql.PreparedStatement}.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsPreparedStatement extends XlsStatement implements UnsupportedPreparedStatement {

    private static final Logger LOGGER = Logger.getLogger(XlsPreparedStatement.class.getName());
    private final ParsedStatement statement;
    private final ParameterMetaData parameterMetaData;
    private final List<Object> parameters = new ArrayList<>();
    private final List<List<Object>> batchParams = new ArrayList<>();
    private boolean closeOnCompletion;
    private ResultSet resultSet = null;

    /** Creates a prepared statement for the given SQL string. */
    public XlsPreparedStatement(XlsConnection conn, String sql) throws SQLException {
        super(conn);
        this.statement = super.parse(sql);
        this.parameterMetaData =
                new SimpleParameterMetaData(SimpleParameterMetaData.countPlaceholders(sql));
    }

    @Override
    public List<Object> getParameters() {
        return parameters;
    }

    @Override
    public boolean execute() throws SQLException {
        checkOpen();
        if (statement instanceof UpdateStatement) {
            setLastUpdateCount(super.doUpdate((UpdateStatement) statement, parameters));
            return false;
        }
        if (statement instanceof DeleteStatement) {
            setLastUpdateCount(super.doDelete((DeleteStatement) statement, parameters));
            return false;
        }
        if (statement instanceof AlterTableStatement) {
            super.doAlterTable((AlterTableStatement) statement);
            setLastUpdateCount(0);
            return false;
        }
        if (statement instanceof TruncateTableStatement) {
            super.doTruncateTable((TruncateTableStatement) statement);
            setLastUpdateCount(0);
            return false;
        }
        this.resultSet = executeQuery();
        if (closeOnCompletion && resultSet != null) {
            resultSet.close();
        }
        if (statement instanceof InsertIntoStatement) {
            setLastUpdateCount(((InsertIntoStatement) statement).getValueRows().size());
        } else {
            setLastUpdateCount(-1);
        }
        return true;
    }

    @Override
    public int executeUpdate() throws SQLException {
        checkOpen();
        if (statement instanceof UpdateStatement) {
            int count = super.doUpdate((UpdateStatement) statement, parameters);
            setLastUpdateCount(count);
            return count;
        }
        if (statement instanceof DeleteStatement) {
            int count = super.doDelete((DeleteStatement) statement, parameters);
            setLastUpdateCount(count);
            return count;
        }
        if (statement instanceof AlterTableStatement) {
            super.doAlterTable((AlterTableStatement) statement);
            setLastUpdateCount(0);
            return 0;
        }
        if (statement instanceof TruncateTableStatement) {
            super.doTruncateTable((TruncateTableStatement) statement);
            setLastUpdateCount(0);
            return 0;
        }
        this.resultSet = executeQuery();
        if (closeOnCompletion && resultSet != null) {
            resultSet.close();
        }
        if (statement instanceof InsertIntoStatement) {
            int count = ((InsertIntoStatement) statement).getValueRows().size();
            setLastUpdateCount(count);
            return count;
        }
        setLastUpdateCount(-1);
        return -1;
    }

    @Override
    public ResultSet executeQuery() throws SQLException {
        checkOpen();
        this.resultSet = null;
        if (statement == null) {
            throw new IllegalStateException("null statement");
        }
        if (statement instanceof SelectStarStatement) {
            return super.doSelect((SelectStarStatement) statement, parameters);
        }
        if (statement instanceof UpdateStatement || statement instanceof DeleteStatement) {
            throw new SQLException("UPDATE and DELETE must be executed via executeUpdate().");
        }
        if (statement instanceof AlterTableStatement) {
            throw new SQLException("ALTER TABLE must be executed via execute() or executeUpdate().");
        }
        if (statement instanceof TruncateTableStatement) {
            throw new SQLException(
                    "TRUNCATE TABLE must be executed via execute() or executeUpdate().");
        }
        if (statement instanceof CreateTableStatement) {
            return super.doCreateTable((CreateTableStatement) statement);
        }
        if (statement instanceof InsertIntoStatement) {
            return super.doInsert(
                    bindInsertParameters((InsertIntoStatement) statement, parameters));
        }
        throw new IllegalStateException(
                "Execute Query Exception: " + statement.getClass().getName());
    }

    private InsertIntoStatement bindInsertParameters(
            InsertIntoStatement iis, List<Object> params) throws SQLException {
        List<List<Object>> boundRows = new ArrayList<>();
        int paramIndex = 0;
        for (List<Object> rawRow : iis.getValueRows()) {
            List<Object> substituted = new ArrayList<>(rawRow);
            for (int i = 0; i < substituted.size(); i++) {
                Object val = substituted.get(i);
                LOGGER.log(Level.FINE, "execute Insert Into Statement: " + val);
                if (val instanceof JdbcParameter) {
                    if (paramIndex >= params.size()) {
                        throw new SQLException("Missing parameter at index " + (paramIndex + 1));
                    }
                    substituted.set(i, params.get(paramIndex++));
                }
            }
            boundRows.add(Collections.unmodifiableList(substituted));
        }
        final List<List<Object>> unmodifiableRows = Collections.unmodifiableList(boundRows);
        final List<Object> firstRow = unmodifiableRows.get(0);
        return new InsertIntoStatement() {
            @Override
            public List<String> getColumns() {
                return iis.getColumns();
            }

            @Override
            public String getTable() {
                return iis.getTable();
            }

            @Override
            public List<Object> getValues() {
                return firstRow;
            }

            @Override
            public List<List<Object>> getValueRows() {
                return unmodifiableRows;
            }
        };
    }

    @Override
    public void addBatch() throws SQLException {
        checkOpen();
        batchParams.add(new ArrayList<>(parameters));
    }

    @Override
    public void clearBatch() throws SQLException {
        checkOpen();
        batchParams.clear();
    }

    @Override
    public int[] executeBatch() throws SQLException {
        checkOpen();
        List<List<Object>> queued = new ArrayList<>(batchParams);
        batchParams.clear();
        List<Object> saved = new ArrayList<>(parameters);
        int[] results = new int[queued.size()];
        try {
            for (int i = 0; i < queued.size(); i++) {
                parameters.clear();
                parameters.addAll(queued.get(i));
                results[i] = executeUpdate();
            }
        } finally {
            parameters.clear();
            parameters.addAll(saved);
        }
        return results;
    }

    @Override
    public ResultSet getResultSet() {
        return resultSet;
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        if (!(statement instanceof SelectStarStatement)) {
            return null;
        }
        if (resultSet != null && !resultSet.isClosed()) {
            return resultSet.getMetaData();
        }
        return resolveSelectMetaData((SelectStarStatement) statement);
    }

    @Override
    public ParameterMetaData getParameterMetaData() throws SQLException {
        checkOpen();
        return parameterMetaData;
    }

    @Override
    public void closeOnCompletion() throws SQLException {
        this.closeOnCompletion = true;
    }

    @Override
    public boolean isCloseOnCompletion() throws SQLException {
        return closeOnCompletion;
    }
}
