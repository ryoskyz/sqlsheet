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

import java.sql.SQLException;
import java.util.Collections;

/** Single-row, multi-column {@link java.sql.ResultSet} returned by simple aggregate queries. */
public class SingleRowAggregateResultSet extends GroupedAggregateResultSet {

    private final Object[] values;
    private int cursor;

    /** Creates a single-row aggregate result set with explicit column metadata and values. */
    public SingleRowAggregateResultSet(
            String[] labels,
            Object[] values,
            int[] sqlTypes,
            String[] typeNames,
            String[] classNames) {
        super(labels, Collections.singletonList(values.clone()), sqlTypes, typeNames, classNames);
        this.values = values.clone();
        this.cursor = 0;
    }

    private void requireRow() throws SQLException {
        checkOpen();
        if (cursor != 1) {
            throw new SQLException("Cursor is not on the result row.");
        }
    }

    @Override
    protected Object readValue(int columnIndex) throws SQLException {
        requireRow();
        if (columnIndex < 1 || columnIndex > values.length) {
            throw new SQLException("Column index out of bounds: " + columnIndex);
        }
        Object val = values[columnIndex - 1];
        setWasNull(val == null);
        return val;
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

    /** Result set metadata shared by single-row and grouped aggregate result sets. */
    static final class AggregateMetaData extends AbstractXlsResultSetMetaData {
        private final String[] labels;
        private final int[] sqlTypes;
        private final String[] typeNames;
        private final String[] classNames;

        /** Creates metadata backed by explicit column labels and SQL type descriptors. */
        AggregateMetaData(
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
