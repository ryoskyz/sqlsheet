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
import java.util.Arrays;

/** Single-row, multi-column {@link java.sql.ResultSet} returned by simple aggregate queries. */
public class SingleRowAggregateResultSet extends AbstractReadOnlyXlsResultSet {

    private final String[] labels;
    private final Object[] values;
    private final AggregateMetaData metadata;
    private int cursor;
    private boolean wasNull;

    /** Creates a single-row aggregate result set with explicit column metadata and values. */
    public SingleRowAggregateResultSet(
            String[] labels,
            Object[] values,
            int[] sqlTypes,
            String[] typeNames,
            String[] classNames) {
        this.labels = labels.clone();
        this.values = values.clone();
        this.metadata = new AggregateMetaData(this.labels, sqlTypes, typeNames, classNames);
        this.cursor = 0;
    }

    private void requireRow() throws SQLException {
        checkOpen();
        if (cursor != 1) {
            throw new SQLException("Cursor is not on the result row.");
        }
    }

    private Object readValue(int columnIndex) throws SQLException {
        requireRow();
        if (columnIndex < 1 || columnIndex > values.length) {
            throw new SQLException("Column index out of bounds: " + columnIndex);
        }
        Object val = values[columnIndex - 1];
        wasNull = val == null;
        return val;
    }

    @Override
    protected AbstractXlsResultSetMetaData resultSetMetaData() {
        return metadata;
    }

    @Override
    protected short getSheetColumnNamed(String name) throws SQLException {
        for (int i = 0; i < labels.length; i++) {
            if (labels[i].equalsIgnoreCase(name)) {
                return (short) i;
            }
        }
        throw new SQLException(
                "Column " + name + " not found. Available Columns are " + Arrays.toString(labels));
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
        // no-op for single-row aggregate result
    }

    @Override
    public boolean wasNull() {
        return wasNull;
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        if (val == null) {
            return false;
        }
        if (val instanceof Boolean) {
            return (Boolean) val;
        }
        if (val instanceof Number) {
            return ((Number) val).doubleValue() != 0d;
        }
        return Boolean.parseBoolean(String.valueOf(val));
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).byteValue() : (byte) 0;
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).shortValue() : (short) 0;
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).intValue() : 0;
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).longValue() : 0L;
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).floatValue() : 0f;
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val instanceof Number ? ((Number) val).doubleValue() : 0d;
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        if (val == null) {
            return null;
        }
        if (val instanceof BigDecimal) {
            return (BigDecimal) val;
        }
        if (val instanceof Long || val instanceof Integer || val instanceof Short || val instanceof Byte) {
            return BigDecimal.valueOf(((Number) val).longValue());
        }
        if (val instanceof Number) {
            return BigDecimal.valueOf(((Number) val).doubleValue());
        }
        return new BigDecimal(String.valueOf(val));
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val == null ? null : String.valueOf(val);
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        if (val == null) {
            return null;
        }
        if (val instanceof Date) {
            return (Date) val;
        }
        throw nyi();
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        if (val == null) {
            return null;
        }
        if (val instanceof Timestamp) {
            return (Timestamp) val;
        }
        throw nyi();
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        return readValue(columnIndex);
    }

    @Override
    public void close() throws SQLException {
        markClosed();
    }

    private static final class AggregateMetaData extends AbstractXlsResultSetMetaData {
        private final String[] labels;
        private final int[] sqlTypes;
        private final String[] typeNames;
        private final String[] classNames;

        private AggregateMetaData(
                String[] labels, int[] sqlTypes, String[] typeNames, String[] classNames) {
            this.labels = labels;
            this.sqlTypes = sqlTypes.clone();
            this.typeNames = typeNames.clone();
            this.classNames = classNames.clone();
            for (int i = 0; i < labels.length; i++) {
                this.columnNames.add(labels[i]);
                this.columnTypeMap.put(i + 1, sqlTypes[i]);
            }
        }

        private int checkColumn(int column) throws SQLException {
            if (column < 1 || column > labels.length) {
                throw new SQLException("Column index out of bounds: " + column);
            }
            return column - 1;
        }

        @Override
        public String getColumnLabel(int column) {
            return column >= 1 && column <= labels.length ? labels[column - 1] : null;
        }

        @Override
        public int getColumnType(int column) throws SQLException {
            return sqlTypes[checkColumn(column)];
        }

        @Override
        public String getColumnTypeName(int column) throws SQLException {
            return typeNames[checkColumn(column)];
        }

        @Override
        public String getColumnClassName(int column) throws SQLException {
            return classNames[checkColumn(column)];
        }
    }
}
