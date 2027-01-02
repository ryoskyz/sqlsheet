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

import com.sqlsheet.parser.SelectColumn;
import com.sqlsheet.parser.WherePredicate;
import java.math.BigDecimal;
import java.sql.Date;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.sql.Types;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * Forward/scroll {@link ResultSet} wrapper projecting a subset of columns and optional {@code AS} aliases over either
 * workbook or streaming result sets.
 */
public final class ProjectedResultSet extends AbstractReadOnlyXlsResultSet {

    private final ResultSet delegate;
    private final int[] sourceIndices;
    private final List<WherePredicate.ValueExpr> expressions;
    private final Map<String, Integer> sourceColumnIndices;
    private final List<Object> params;
    private final ProjectedMetaData metadata;
    private boolean lastExprWasNull;

    private ProjectedResultSet(
            ResultSet delegate,
            int[] sourceIndices,
            List<WherePredicate.ValueExpr> expressions,
            Map<String, Integer> sourceColumnIndices,
            List<Object> params,
            ProjectedMetaData metadata) {
        this.delegate = delegate;
        this.sourceIndices = sourceIndices;
        this.expressions = expressions;
        this.sourceColumnIndices = sourceColumnIndices;
        this.params = params != null ? params : Collections.emptyList();
        this.metadata = metadata;
    }

    /**
     * Wraps {@code delegate} with column projection when {@code projected} is non-empty, or returns {@code delegate}
     * unchanged for {@code SELECT *}.
     */
    public static ResultSet wrapIfNeeded(ResultSet delegate, List<SelectColumn> projected)
            throws SQLException {
        return wrapIfNeeded(delegate, projected, Collections.emptyList());
    }

    /** Wraps {@code delegate} with column projection and optional expression parameters. */
    public static ResultSet wrapIfNeeded(
            ResultSet delegate, List<SelectColumn> projected, List<Object> params)
            throws SQLException {
        if (projected == null || projected.isEmpty()) {
            return delegate;
        }
        ResultSetMetaData sourceMeta = delegate.getMetaData();
        int sourceCount = sourceMeta.getColumnCount();
        int[] indices = new int[projected.size()];
        List<WherePredicate.ValueExpr> exprs = new ArrayList<>(projected.size());
        Map<String, Integer> sourceCols = new HashMap<>();
        List<String> names = new ArrayList<>(projected.size());
        List<String> labels = new ArrayList<>(projected.size());
        List<Integer> types = new ArrayList<>(projected.size());
        for (int i = 0; i < projected.size(); i++) {
            SelectColumn sel = projected.get(i);
            WherePredicate.ValueExpr expr = sel.getExpression();
            exprs.add(expr);
            if (expr != null) {
                indices[i] = -1;
                for (String refCol : expr.getReferencedColumns()) {
                    sourceCols.put(
                            refCol,
                            resolveClauseColumnIndex(sourceMeta, refCol, sourceCount, "SELECT"));
                }
                names.add(sel.getLabel());
                labels.add(sel.getLabel());
                types.add(Types.OTHER);
            } else {
                int srcIdx = resolveClauseColumnIndex(
                        sourceMeta, sel.getColumnName(), sourceCount, "SELECT");
                indices[i] = srcIdx;
                names.add(sourceMeta.getColumnName(srcIdx));
                labels.add(sel.getLabel());
                types.add(sourceMeta.getColumnType(srcIdx));
            }
        }
        ProjectedMetaData meta = new ProjectedMetaData(names, labels, types);
        ProjectedResultSet wrapped =
                new ProjectedResultSet(delegate, indices, exprs, sourceCols, params, meta);
        wrapped.setStatement(delegate.getStatement());
        return wrapped;
    }

    private boolean isExpressionColumn(int projectedIndex) throws SQLException {
        checkOpen();
        if (projectedIndex < 1 || projectedIndex > sourceIndices.length) {
            throw new SQLException("Projected column index out of bounds: " + projectedIndex);
        }
        return expressions.get(projectedIndex - 1) != null;
    }

    private Object evalExpression(int projectedIndex) throws SQLException {
        WherePredicate.ValueExpr expr = expressions.get(projectedIndex - 1);
        Object val = expr.evaluate(col -> readSourceObject(sourceColumnIndices.get(col)), params);
        lastExprWasNull = val == null;
        return val;
    }

    private Object readSourceObject(Integer idx) {
        if (idx == null) {
            return null;
        }
        try {
            return delegate.getObject(idx);
        } catch (SQLException e) {
            throw new IllegalStateException(e);
        }
    }

    private int mapIndex(int projectedIndex) throws SQLException {
        checkOpen();
        if (projectedIndex < 1 || projectedIndex > sourceIndices.length) {
            throw new SQLException("Projected column index out of bounds: " + projectedIndex);
        }
        int mapped = sourceIndices[projectedIndex - 1];
        if (mapped < 0) {
            throw new SQLException("Column " + projectedIndex + " is a computed expression.");
        }
        lastExprWasNull = false;
        return mapped;
    }

    @Override
    protected AbstractXlsResultSetMetaData resultSetMetaData() {
        return metadata;
    }

    @Override
    protected short getSheetColumnNamed(String name) throws SQLException {
        for (short i = 0; i < metadata.labels.size(); i++) {
            if (metadata.labels.get(i).equalsIgnoreCase(name)) {
                return i;
            }
        }
        for (short i = 0; i < metadata.getColumnCount(); i++) {
            if (metadata.getColumnName(i + 1).equalsIgnoreCase(name)) {
                return i;
            }
        }
        throw new SQLException(
                "Column "
                        + name
                        + " not found. Available Columns are "
                        + Arrays.deepToString(metadata.labels.toArray(new String[0])));
    }

    @Override
    public boolean next() throws SQLException {
        checkOpen();
        return delegate.next();
    }

    @Override
    public boolean previous() throws SQLException {
        checkOpen();
        return delegate.previous();
    }

    @Override
    public boolean first() throws SQLException {
        checkOpen();
        return delegate.first();
    }

    @Override
    public boolean last() throws SQLException {
        checkOpen();
        return delegate.last();
    }

    @Override
    public void beforeFirst() throws SQLException {
        checkOpen();
        delegate.beforeFirst();
    }

    @Override
    public void afterLast() throws SQLException {
        checkOpen();
        delegate.afterLast();
    }

    @Override
    public boolean absolute(int row) throws SQLException {
        checkOpen();
        return delegate.absolute(row);
    }

    @Override
    public boolean isBeforeFirst() throws SQLException {
        checkOpen();
        return delegate.isBeforeFirst();
    }

    @Override
    public boolean isAfterLast() throws SQLException {
        checkOpen();
        return delegate.isAfterLast();
    }

    @Override
    public boolean isFirst() throws SQLException {
        checkOpen();
        return delegate.isFirst();
    }

    @Override
    public boolean isLast() throws SQLException {
        checkOpen();
        return delegate.isLast();
    }

    @Override
    public int getRow() throws SQLException {
        return delegate.getRow();
    }

    @Override
    public int getType() throws SQLException {
        return delegate.getType();
    }

    @Override
    public int getFetchDirection() throws SQLException {
        return delegate.getFetchDirection();
    }

    @Override
    public int getFetchSize() throws SQLException {
        return delegate.getFetchSize();
    }

    @Override
    public void setFetchSize(int rows) throws SQLException {
        delegate.setFetchSize(rows);
    }

    @Override
    public boolean wasNull() throws SQLException {
        return lastExprWasNull || delegate.wasNull();
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            return GroupedAggregateResultSet.coerceBoolean(evalExpression(columnIndex));
        }
        return delegate.getBoolean(mapIndex(columnIndex));
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? (byte) 0 : requireNumber(val).byteValue();
        }
        return delegate.getByte(mapIndex(columnIndex));
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? (short) 0 : requireNumber(val).shortValue();
        }
        return delegate.getShort(mapIndex(columnIndex));
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? 0 : requireNumber(val).intValue();
        }
        return delegate.getInt(mapIndex(columnIndex));
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? 0L : requireNumber(val).longValue();
        }
        return delegate.getLong(mapIndex(columnIndex));
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? 0f : requireNumber(val).floatValue();
        }
        return delegate.getFloat(mapIndex(columnIndex));
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? 0d : requireNumber(val).doubleValue();
        }
        return delegate.getDouble(mapIndex(columnIndex));
    }

    private static Number requireNumber(Object val) throws SQLException {
        if (val instanceof Number) {
            return (Number) val;
        }
        throw new SQLException("Cannot convert computed value to Number: " + val);
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            return GroupedAggregateResultSet.coerceBigDecimal(evalExpression(columnIndex));
        }
        return delegate.getBigDecimal(mapIndex(columnIndex));
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            Object val = evalExpression(columnIndex);
            return val == null ? null : String.valueOf(val);
        }
        return delegate.getString(mapIndex(columnIndex));
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            return GroupedAggregateResultSet.coerceDate(evalExpression(columnIndex));
        }
        return delegate.getDate(mapIndex(columnIndex));
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            return GroupedAggregateResultSet.coerceTimestamp(evalExpression(columnIndex));
        }
        return delegate.getTimestamp(mapIndex(columnIndex));
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        if (isExpressionColumn(columnIndex)) {
            return evalExpression(columnIndex);
        }
        return delegate.getObject(mapIndex(columnIndex));
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        delegate.close();
    }

    private static final class ProjectedMetaData extends AbstractXlsResultSetMetaData {
        private final List<String> labels;

        private ProjectedMetaData(
                List<String> names, List<String> labels, List<Integer> types) {
            this.columnNames.addAll(names);
            this.labels = labels;
            for (int i = 0; i < types.size(); i++) {
                this.columnTypeMap.put(i + 1, types.get(i));
            }
        }

        @Override
        public String getColumnLabel(int column) {
            return labels.get(column - 1);
        }
    }
}
