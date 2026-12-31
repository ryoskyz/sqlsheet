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
import java.math.BigDecimal;
import java.sql.Date;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * Forward/scroll {@link ResultSet} wrapper projecting a subset of columns and optional {@code AS} aliases over either
 * workbook or streaming result sets.
 */
public final class ProjectedResultSet extends AbstractXlsResultSet {

    private final ResultSet delegate;
    private final int[] sourceIndices;
    private final ProjectedMetaData metadata;

    private ProjectedResultSet(
            ResultSet delegate, int[] sourceIndices, ProjectedMetaData metadata) {
        this.delegate = delegate;
        this.sourceIndices = sourceIndices;
        this.metadata = metadata;
    }

    /**
     * Wraps {@code delegate} with column projection when {@code projected} is non-empty, or returns {@code delegate}
     * unchanged for {@code SELECT *}.
     */
    public static ResultSet wrapIfNeeded(ResultSet delegate, List<SelectColumn> projected)
            throws SQLException {
        if (projected == null || projected.isEmpty()) {
            return delegate;
        }
        ResultSetMetaData sourceMeta = delegate.getMetaData();
        int sourceCount = sourceMeta.getColumnCount();
        int[] indices = new int[projected.size()];
        List<String> names = new ArrayList<>(projected.size());
        List<String> labels = new ArrayList<>(projected.size());
        List<Integer> types = new ArrayList<>(projected.size());
        for (int i = 0; i < projected.size(); i++) {
            SelectColumn sel = projected.get(i);
            int srcIdx = resolveClauseColumnIndex(sourceMeta, sel.getColumnName(), sourceCount, "SELECT");
            indices[i] = srcIdx;
            names.add(sourceMeta.getColumnName(srcIdx));
            labels.add(sel.getLabel());
            types.add(sourceMeta.getColumnType(srcIdx));
        }
        ProjectedMetaData meta = new ProjectedMetaData(names, labels, types);
        ProjectedResultSet wrapped = new ProjectedResultSet(delegate, indices, meta);
        wrapped.setStatement(delegate.getStatement());
        return wrapped;
    }

    private int mapIndex(int projectedIndex) throws SQLException {
        checkOpen();
        if (projectedIndex < 1 || projectedIndex > sourceIndices.length) {
            throw new SQLException("Projected column index out of bounds: " + projectedIndex);
        }
        return sourceIndices[projectedIndex - 1];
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
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        return metadata;
    }

    @Override
    public int findColumn(String columnLabel) throws SQLException {
        checkOpen();
        return getSheetColumnNamed(columnLabel);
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
        return delegate.isBeforeFirst();
    }

    @Override
    public boolean isAfterLast() throws SQLException {
        return delegate.isAfterLast();
    }

    @Override
    public boolean isFirst() throws SQLException {
        return delegate.isFirst();
    }

    @Override
    public boolean isLast() throws SQLException {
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
        return delegate.wasNull();
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        return delegate.getBoolean(mapIndex(columnIndex));
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        return delegate.getByte(mapIndex(columnIndex));
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        return delegate.getShort(mapIndex(columnIndex));
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        return delegate.getInt(mapIndex(columnIndex));
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        return delegate.getLong(mapIndex(columnIndex));
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        return delegate.getFloat(mapIndex(columnIndex));
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        return delegate.getDouble(mapIndex(columnIndex));
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        return delegate.getBigDecimal(mapIndex(columnIndex));
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        return delegate.getString(mapIndex(columnIndex));
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        return delegate.getDate(mapIndex(columnIndex));
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        return delegate.getTimestamp(mapIndex(columnIndex));
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        return delegate.getObject(mapIndex(columnIndex));
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        delegate.close();
    }

    @Override
    public void moveToInsertRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void insertRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBoolean(int col, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBoolean(String col, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(int col, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(String col, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(int col, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(String col, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(int col, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(String col, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(int col, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(String col, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(int col, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(String col, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(int col, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(String col, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(int col) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(String col) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(int col, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(String col, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(int col, Object x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(String col, Object x) throws SQLException {
        throw nyi();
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
