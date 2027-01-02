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
import com.sqlsheet.ProjectedResultSet;
import com.sqlsheet.SingleRowAggregateResultSet;
import com.sqlsheet.XlsDriver;
import com.sqlsheet.XlsStatement;
import com.sqlsheet.parser.AggregateItem;
import com.sqlsheet.parser.CreateTableStatement;
import com.sqlsheet.parser.DeleteStatement;
import com.sqlsheet.parser.InsertIntoStatement;
import com.sqlsheet.parser.MetadataQueryStatement;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.TruncateTableStatement;
import com.sqlsheet.parser.UpdateStatement;
import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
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
        boolean isInsertSelect = parsed instanceof InsertIntoStatement
                && ((InsertIntoStatement) parsed).getSelectSource() != null;
        if (parsed instanceof MetadataQueryStatement) {
            return executeMetadataQuery(connection, (MetadataQueryStatement) parsed);
        } else if (parsed instanceof SelectStarStatement) {
            SelectStarStatement sss = (SelectStarStatement) parsed;
            if (sss.getIntoTable() != null) {
                throw new SQLException("Connection is read-only.", XlsDriver.SQLSTATE_READ_ONLY);
            }
            return doSelect(sss);
        } else if (parsed instanceof UpdateStatement
                || parsed instanceof DeleteStatement
                || parsed instanceof TruncateTableStatement
                || parsed instanceof CreateTableStatement
                || isInsertSelect) {
            throw new SQLException("Connection is read-only.", XlsDriver.SQLSTATE_READ_ONLY);
        } else {
            throw new IllegalStateException(parsed.getClass().getName());
        }
    }

    /** Executes a parsed {@code SELECT *} statement in streaming mode. */
    protected ResultSet doSelect(SelectStarStatement sss) throws SQLException {
        return doSelect(sss, Collections.emptyList());
    }

    /** Executes a parsed {@code SELECT *} statement with bound parameters in streaming mode. */
    protected ResultSet doSelect(SelectStarStatement sss, List<Object> params)
            throws SQLException {
        if (sss.getTable() == null) {
            setLastUpdateCount(-1);
            SingleRowAggregateResultSet result =
                    XlsStatement.evaluateFromLessSelect(sss, params);
            result.setStatement(this);
            return result;
        }
        if (!sss.getOrderBy().isEmpty() || sss.isDistinct() || sss.isGroupedQuery()) {
            throw XlsDriver.notSupported();
        }
        int limit = effectiveLimit(sss.getLimit());
        boolean hasFilter = sss.getWhere() != null || limit >= 0 || sss.getOffset() > 0;
        int headline = connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE);
        int firstCol = connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL);
        setLastUpdateCount(-1);
        StreamingRowSource rowSource = connection.getRowSource();
        if (sss.isCountQuery() || !sss.getAggregates().isEmpty()) {
            return executeAggregateSelect(sss, params, rowSource, headline, firstCol);
        }
        if (rowSource != null) {
            StreamingRowResultSet rs = hasFilter ? null : rowStream2rs.get(sss.getTable());
            if (rs == null || rs.isClosed()) {
                rs = new StreamingRowResultSet(rowSource, sss.getTable(), headline, firstCol);
                configureFiltered(rs, sss, params, limit);
                if (!hasFilter) {
                    rowStream2rs.put(sss.getTable(), rs);
                }
            }
            return ProjectedResultSet.wrapIfNeeded(rs, sss.getProjectedColumns(), params);
        }
        if (hasFilter) {
            org.apache.poi.ss.usermodel.Sheet sheet =
                    XlsStatement.getSheetNamed(connection.getWorkBook(), sss.getTable());
            return ProjectedResultSet.wrapIfNeeded(
                    configureFiltered(
                            new XlsStreamResultSet(sheet, headline, firstCol), sss, params, limit),
                    sss.getProjectedColumns(),
                    params);
        }
        return ProjectedResultSet.wrapIfNeeded(
                findOrCreateResultSetFor(sss.getTable()), sss.getProjectedColumns(), params);
    }

    private ResultSet executeAggregateSelect(
            SelectStarStatement sss,
            List<Object> params,
            StreamingRowSource rowSource,
            int headline,
            int firstCol)
            throws SQLException {
        List<AggregateItem> items = XlsStatement.resolveAggregateItems(sss);
        for (AggregateItem item : items) {
            if (item.isDistinct()) {
                throw XlsDriver.notSupported();
            }
        }
        SingleRowAggregateResultSet result;
        if (rowSource != null) {
            try (StreamingRowResultSet rs =
                    new StreamingRowResultSet(rowSource, sss.getTable(), headline, firstCol)) {
                rs.setStatement(this);
                rs.applyFilter(sss.getWhere(), params, -1, 0);
                result = XlsStatement.evaluateAggregates(rs, items, params);
            }
        } else {
            org.apache.poi.ss.usermodel.Sheet sheet =
                    XlsStatement.getSheetNamed(connection.getWorkBook(), sss.getTable());
            try (XlsStreamResultSet rs = new XlsStreamResultSet(sheet, headline, firstCol)) {
                rs.setStatement(this);
                rs.applyFilter(sss.getWhere(), params, -1, 0);
                result = XlsStatement.evaluateAggregates(rs, items, params);
            }
        }
        result.setStatement(this);
        return result;
    }

    private XlsStreamResultSet configureFiltered(
            XlsStreamResultSet rs, SelectStarStatement sss, List<Object> params, int limit)
            throws SQLException {
        rs.setStatement(this);
        rs.applyFilter(sss.getWhere(), params, limit, sss.getOffset());
        return rs;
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
        return ResultSet.CONCUR_READ_ONLY;
    }

    @Override
    public int getResultSetType() throws SQLException {
        return ResultSet.TYPE_FORWARD_ONLY;
    }

    @Override
    public int getResultSetHoldability() throws SQLException {
        return ResultSet.CLOSE_CURSORS_AT_COMMIT;
    }
}
