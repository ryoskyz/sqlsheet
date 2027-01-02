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

import com.sqlsheet.SimpleParameterMetaData;
import com.sqlsheet.UnsupportedPreparedStatement;
import com.sqlsheet.XlsStatement;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import java.sql.ParameterMetaData;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.ss.usermodel.Sheet;

/**
 * SqlSheet implementation of {@link java.sql.PreparedStatement} which uses streaming over Excel.
 *
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsStreamPreparedStatement
        extends XlsStreamStatement implements UnsupportedPreparedStatement {

    private final ParsedStatement statement;
    private final ParameterMetaData parameterMetaData;
    private final List<Object> parameters = new ArrayList<>();
    private final ResultSetMetaData metadata;
    private boolean closeOnCompletion;

    /** Creates a streaming prepared statement for the given SQL string and sheet offsets. */
    public XlsStreamPreparedStatement(
            XlsStreamConnection conn, String sql, int firstSheetRowOffset, int firstSheetColOffset)
            throws SQLException {
        super(conn);
        this.statement = super.parse(sql);
        this.parameterMetaData =
                new SimpleParameterMetaData(SimpleParameterMetaData.countPlaceholders(sql));

        if (this.statement instanceof SelectStarStatement) {
            String tableName = ((SelectStarStatement) this.statement).getTable();
            StreamingRowSource rowSource = conn.getRowSource();
            if (tableName == null) {
                metadata = null;
            } else if (rowSource != null) {
                try (StreamingRowResultSet metaRs = new StreamingRowResultSet(
                        rowSource, tableName, firstSheetRowOffset, firstSheetColOffset)) {
                    metadata = metaRs.getMetaData();
                }
            } else {
                Sheet sheet = XlsStatement.getSheetNamed(conn.workbook, tableName);
                XlsStreamResultSet metaRs =
                        new XlsStreamResultSet(sheet, firstSheetRowOffset, firstSheetColOffset);
                metadata = metaRs.getMetaData();
            }
        } else {
            metadata = null;
        }
    }

    @Override
    public List<Object> getParameters() {
        return parameters;
    }

    @Override
    public boolean execute() throws SQLException {
        checkOpen();
        ResultSet rs = executeQuery();
        if (closeOnCompletion) {
            rs.close();
        }
        return true;
    }

    @Override
    public int executeUpdate() throws SQLException {
        checkOpen();
        ResultSet rs = executeQuery();
        if (closeOnCompletion) {
            rs.close();
        }
        return -1;
    }

    @Override
    public ResultSet executeQuery() throws SQLException {
        checkOpen();
        if (statement == null) {
            throw new IllegalStateException("null statement");
        }
        if (statement instanceof SelectStarStatement) {
            return super.doSelect((SelectStarStatement) statement, parameters);
        }
        throw new IllegalStateException(
                "Execute Query Exception: " + statement.getClass().getName());
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        return metadata;
    }

    @Override
    public ParameterMetaData getParameterMetaData() throws SQLException {
        checkOpen();
        return parameterMetaData;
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
