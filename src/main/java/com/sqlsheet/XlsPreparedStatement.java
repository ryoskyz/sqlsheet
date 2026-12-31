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

import com.sqlsheet.parser.CreateTableStatement;
import com.sqlsheet.parser.DeleteStatement;
import com.sqlsheet.parser.InsertIntoStatement;
import com.sqlsheet.parser.JdbcParameter;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.UpdateStatement;
import java.sql.ResultSet;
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
    private final List<Object> parameters = new ArrayList<>();
    private boolean closeOnCompletion;
    private ResultSet resultSet = null;

    /** Creates a prepared statement for the given SQL string. */
    public XlsPreparedStatement(XlsConnection conn, String sql) throws SQLException {
        super(conn);
        this.statement = super.parse(sql);
    }

    @Override
    public List<Object> getParameters() {
        return parameters;
    }

    @Override
    public boolean execute() throws SQLException {
        checkOpen();
        if (statement instanceof UpdateStatement) {
            super.doUpdate((UpdateStatement) statement, parameters);
            return false;
        }
        if (statement instanceof DeleteStatement) {
            super.doDelete((DeleteStatement) statement, parameters);
            return false;
        }
        this.resultSet = executeQuery();
        if (closeOnCompletion && resultSet != null) {
            resultSet.close();
        }
        return true;
    }

    @Override
    public int executeUpdate() throws SQLException {
        checkOpen();
        if (statement instanceof UpdateStatement) {
            return super.doUpdate((UpdateStatement) statement, parameters);
        }
        if (statement instanceof DeleteStatement) {
            return super.doDelete((DeleteStatement) statement, parameters);
        }
        this.resultSet = executeQuery();
        if (closeOnCompletion && resultSet != null) {
            resultSet.close();
        }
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
        if (statement instanceof CreateTableStatement) {
            return super.doCreateTable((CreateTableStatement) statement);
        }
        if (statement instanceof InsertIntoStatement) {
            final InsertIntoStatement iis = (InsertIntoStatement) statement;
            final List<Object> substitutedValues = new ArrayList<>(iis.getValues());
            int paramIndex = 0;
            for (int i = 0; i < substitutedValues.size(); i++) {
                Object val = substitutedValues.get(i);
                LOGGER.log(Level.FINE, "execute Insert Into Statement: " + val);
                if (val instanceof JdbcParameter) {
                    if (paramIndex >= parameters.size()) {
                        throw new SQLException("Missing parameter at index " + (paramIndex + 1));
                    }
                    substitutedValues.set(i, parameters.get(paramIndex++));
                }
            }
            final List<Object> unmodifiableValues =
                    Collections.unmodifiableList(substitutedValues);
            return super.doInsert(
                    new InsertIntoStatement() {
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
                            return unmodifiableValues;
                        }
                    });
        }
        throw new IllegalStateException(
                "Execute Query Exception: " + statement.getClass().getName());
    }

    @Override
    public ResultSet getResultSet() {
        return resultSet;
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
