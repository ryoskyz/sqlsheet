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
import java.util.List;

/**
 * Multi-row read-only {@link java.sql.ResultSet} used for {@code GROUP BY} / {@code HAVING} and constant-row queries.
 */
public class GroupedAggregateResultSet extends AbstractReadOnlyXlsResultSet {

    private final String[] labels;
    private final List<Object[]> rows;
    private final SingleRowAggregateResultSet.AggregateMetaData metadata;
    private int cursor = -1;
    private boolean wasNull;

    /** Creates a multi-row result set with explicit column metadata and row arrays. */
    public GroupedAggregateResultSet(
            String[] labels,
            List<Object[]> rows,
            int[] sqlTypes,
            String[] typeNames,
            String[] classNames) {
        this.labels = labels.clone();
        this.rows = List.copyOf(rows);
        this.metadata = new SingleRowAggregateResultSet.AggregateMetaData(
                this.labels, sqlTypes, typeNames, classNames);
    }

    /** Records whether the last read value was {@code null}. */
    protected void setWasNull(boolean isNull) {
        this.wasNull = isNull;
    }

    /** Reads the value at the 1-based {@code columnIndex} on the current row. */
    protected Object readValue(int columnIndex) throws SQLException {
        checkOpen();
        if (cursor < 0 || cursor >= rows.size()) {
            throw new SQLException("Cursor is not on a valid row.");
        }
        if (columnIndex < 1 || columnIndex > labels.length) {
            throw new SQLException("Column index out of bounds: " + columnIndex);
        }
        Object val = rows.get(cursor)[columnIndex - 1];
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
        if (cursor + 1 < rows.size()) {
            cursor++;
            return true;
        }
        cursor = rows.size();
        return false;
    }

    @Override
    public boolean previous() throws SQLException {
        checkOpen();
        if (cursor > 0) {
            cursor--;
            return cursor < rows.size();
        }
        cursor = -1;
        return false;
    }

    @Override
    public boolean first() throws SQLException {
        checkOpen();
        if (rows.isEmpty()) {
            cursor = -1;
            return false;
        }
        cursor = 0;
        return true;
    }

    @Override
    public boolean last() throws SQLException {
        checkOpen();
        if (rows.isEmpty()) {
            cursor = 0;
            return false;
        }
        cursor = rows.size() - 1;
        return true;
    }

    @Override
    public boolean absolute(int row) throws SQLException {
        checkOpen();
        int target = row < 0 ? rows.size() + row : row - 1;
        if (target >= 0 && target < rows.size()) {
            cursor = target;
            return true;
        }
        cursor = target < 0 ? -1 : rows.size();
        return false;
    }

    @Override
    public void beforeFirst() throws SQLException {
        checkOpen();
        cursor = -1;
    }

    @Override
    public void afterLast() throws SQLException {
        checkOpen();
        cursor = rows.size();
    }

    @Override
    public boolean isBeforeFirst() {
        return cursor < 0;
    }

    @Override
    public boolean isAfterLast() {
        return cursor >= rows.size();
    }

    @Override
    public boolean isFirst() {
        return !rows.isEmpty() && cursor == 0;
    }

    @Override
    public boolean isLast() {
        return !rows.isEmpty() && cursor == rows.size() - 1;
    }

    @Override
    public int getRow() {
        return cursor >= 0 && cursor < rows.size() ? cursor + 1 : 0;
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
        // no-op for in-memory aggregate result
    }

    @Override
    public boolean wasNull() {
        return wasNull;
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        return readValue(columnIndex);
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        Object val = readValue(columnIndex);
        return val == null ? null : String.valueOf(val);
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        return coerceBoolean(readValue(columnIndex));
    }

    /** Coerces a scalar value to {@code boolean}. */
    static boolean coerceBoolean(Object val) {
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
        return coerceBigDecimal(readValue(columnIndex));
    }

    /** Coerces a scalar value to {@link BigDecimal}, or returns {@code null}. */
    static BigDecimal coerceBigDecimal(Object val) throws SQLException {
        if (val == null) {
            return null;
        }
        if (val instanceof BigDecimal) {
            return (BigDecimal) val;
        }
        if (val instanceof Long
                || val instanceof Integer
                || val instanceof Short
                || val instanceof Byte) {
            return BigDecimal.valueOf(((Number) val).longValue());
        }
        if (val instanceof Number) {
            return BigDecimal.valueOf(((Number) val).doubleValue());
        }
        try {
            return new BigDecimal(String.valueOf(val));
        } catch (NumberFormatException e) {
            throw new SQLException("Cannot convert value to BigDecimal: " + val, e);
        }
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        return coerceDate(readValue(columnIndex));
    }

    /** Coerces a scalar value to {@link Date}, or returns {@code null}. */
    static Date coerceDate(Object val) throws SQLException {
        if (val == null) {
            return null;
        }
        if (val instanceof Date) {
            return (Date) val;
        }
        if (val instanceof Timestamp) {
            return new Date(((Timestamp) val).getTime());
        }
        throw XlsDriver.notSupported();
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        return coerceTimestamp(readValue(columnIndex));
    }

    /** Coerces a scalar value to {@link Timestamp}, or returns {@code null}. */
    static Timestamp coerceTimestamp(Object val) throws SQLException {
        if (val == null) {
            return null;
        }
        if (val instanceof Timestamp) {
            return (Timestamp) val;
        }
        if (val instanceof Date) {
            return new Timestamp(((Date) val).getTime());
        }
        throw XlsDriver.notSupported();
    }

    @Override
    public void close() throws SQLException {
        markClosed();
    }
}
