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

import java.math.BigDecimal;
import java.sql.Date;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.sql.Types;

/** Single-row, single-column {@link java.sql.ResultSet} returned by {@code SELECT COUNT(*|expr)}. */
public final class SingleRowCountResultSet extends AbstractReadOnlyXlsResultSet {

    private final String label;
    private final long count;
    private final CountMetaData metadata;
    private int cursor;

    /** Creates a count result set holding the given column label and row count. */
    public SingleRowCountResultSet(String label, long count) {
        this.label = label != null && !label.isEmpty() ? label : "COUNT(*)";
        this.count = count;
        this.metadata = new CountMetaData(this.label);
        this.cursor = 0;
    }

    private void requireRow() throws SQLException {
        checkOpen();
        if (cursor != 1) {
            throw new SQLException("Cursor is not on the result row.");
        }
    }

    private void checkColumnIndex(int columnIndex) throws SQLException {
        requireRow();
        if (columnIndex != 1) {
            throw new SQLException("Column index out of bounds: " + columnIndex);
        }
    }

    @Override
    protected AbstractXlsResultSetMetaData resultSetMetaData() {
        return metadata;
    }

    @Override
    protected short getSheetColumnNamed(String name) throws SQLException {
        if (label.equalsIgnoreCase(name)) {
            return 0;
        }
        throw new SQLException("Column " + name + " not found. Available Columns are [" + label + "]");
    }

    @Override
    public boolean next() throws SQLException {
        checkOpen();
        if (cursor == 0) {
            cursor = 1;
            return true;
        }
        cursor = 2;
        return false;
    }

    @Override
    public boolean previous() throws SQLException {
        checkOpen();
        if (cursor == 2) {
            cursor = 1;
            return true;
        }
        cursor = 0;
        return false;
    }

    @Override
    public boolean first() throws SQLException {
        checkOpen();
        cursor = 1;
        return true;
    }

    @Override
    public boolean last() throws SQLException {
        checkOpen();
        cursor = 1;
        return true;
    }

    @Override
    public boolean absolute(int row) throws SQLException {
        checkOpen();
        if (row == 1 || row == -1) {
            cursor = 1;
            return true;
        }
        cursor = row < 1 ? 0 : 2;
        return false;
    }

    @Override
    public void beforeFirst() throws SQLException {
        checkOpen();
        cursor = 0;
    }

    @Override
    public void afterLast() throws SQLException {
        checkOpen();
        cursor = 2;
    }

    @Override
    public boolean isBeforeFirst() {
        return cursor == 0;
    }

    @Override
    public boolean isAfterLast() {
        return cursor == 2;
    }

    @Override
    public boolean isFirst() {
        return cursor == 1;
    }

    @Override
    public boolean isLast() {
        return cursor == 1;
    }

    @Override
    public int getRow() {
        return cursor == 1 ? 1 : 0;
    }

    @Override
    public int getType() {
        return TYPE_FORWARD_ONLY;
    }

    @Override
    public int getFetchDirection() {
        return FETCH_FORWARD;
    }

    @Override
    public int getFetchSize() {
        return 0;
    }

    @Override
    public void setFetchSize(int rows) {
        // no-op for single-row count result
    }

    @Override
    public boolean wasNull() {
        return false;
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return count != 0;
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return (byte) count;
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return (short) count;
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return Math.toIntExact(count);
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return count;
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return count;
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return count;
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return BigDecimal.valueOf(count);
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return Long.toString(count);
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        checkColumnIndex(columnIndex);
        return count;
    }

    @Override
    public void close() throws SQLException {
        markClosed();
    }

    private static final class CountMetaData extends AbstractXlsResultSetMetaData {
        private final String label;

        private CountMetaData(String label) {
            this.label = label;
            this.columnNames.add(label);
            this.columnTypeMap.put(1, Types.BIGINT);
        }

        private void requireFirstColumn(int column) throws SQLException {
            if (column != 1) {
                throw new SQLException("Column index out of bounds: " + column);
            }
        }

        @Override
        public String getColumnLabel(int column) {
            return label;
        }

        @Override
        public int getColumnType(int column) throws SQLException {
            requireFirstColumn(column);
            return Types.BIGINT;
        }

        @Override
        public String getColumnTypeName(int column) throws SQLException {
            requireFirstColumn(column);
            return "BIGINT";
        }

        @Override
        public String getColumnClassName(int column) throws SQLException {
            requireFirstColumn(column);
            return Long.class.getName();
        }
    }
}
