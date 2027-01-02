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
package com.sqlsheet.stream;

import com.sqlsheet.AbstractXlsResultSetMetaData;
import java.io.IOException;
import java.math.BigDecimal;
import java.sql.Date;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.sql.Types;
import java.util.Iterator;

/** Forward-only {@link java.sql.ResultSet} backed by a {@link StreamingRowSource} sheet cursor. */
public class StreamingRowResultSet extends XlsStreamResultSet {

    private final Iterator<Object[]> rowIterator;
    private final int firstSheetColOffset;
    private final RowMetaData metadata;
    private Object[] currentRow;
    private int streamRowNum;
    private boolean wasNull;

    /** Creates a streaming result set positioned before the first data row. */
    public StreamingRowResultSet(
            StreamingRowSource source,
            String sheetName,
            int firstSheetRowOffset,
            int firstSheetColOffset)
            throws SQLException {
        super(firstSheetColOffset);
        this.firstSheetColOffset = firstSheetColOffset;
        try {
            this.rowIterator = source.openSheet(sheetName);
        } catch (IOException e) {
            throw new SQLException("Failed to open streaming sheet: " + sheetName, e);
        }
        Object[] header = null;
        for (int i = 0; i < firstSheetRowOffset && rowIterator.hasNext(); i++) {
            header = rowIterator.next();
        }
        if (header == null) {
            throw new SQLException("No header row in sheet: " + sheetName);
        }
        Object[] firstData = rowIterator.hasNext() ? rowIterator.next() : null;
        this.metadata = new RowMetaData(header, firstData, firstSheetColOffset);
        this.currentRow = null;
        this.streamRowNum = 0;
        this.bufferedFirstData = firstData;
        this.useBufferedFirst = firstData != null;
    }

    private Object[] bufferedFirstData;
    private boolean useBufferedFirst;

    private Object valueAtRow(Object[] targetRow, int columnIndex) {
        int idx = columnIndex + firstSheetColOffset - 1;
        return targetRow != null && idx >= 0 && idx < targetRow.length ? targetRow[idx] : null;
    }

    private Object valueAt(int columnIndex) throws SQLException {
        checkOpen();
        Object val = valueAtRow(currentRow, columnIndex);
        wasNull = val == null;
        return val;
    }

    @Override
    protected AbstractXlsResultSetMetaData resultSetMetaData() {
        return metadata;
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        return metadata;
    }

    @Override
    public boolean next() throws SQLException {
        checkOpen();
        while (hasFilterQuota()) {
            Object[] candidate;
            if (useBufferedFirst) {
                useBufferedFirst = false;
                candidate = bufferedFirstData;
                bufferedFirstData = null;
            } else if (rowIterator.hasNext()) {
                candidate = rowIterator.next();
            } else {
                break;
            }
            if (acceptFilteredRow(col -> valueAtRow(candidate, getWhereCols().get(col)))) {
                currentRow = candidate;
                streamRowNum++;
                afterLast = false;
                return true;
            }
        }
        currentRow = null;
        afterLast = true;
        return false;
    }

    @Override
    public boolean isBeforeFirst() throws SQLException {
        checkOpen();
        return streamRowNum == 0 && !afterLast;
    }

    @Override
    public boolean isAfterLast() throws SQLException {
        checkOpen();
        return afterLast;
    }

    @Override
    public boolean isFirst() throws SQLException {
        checkOpen();
        return streamRowNum == 1 && !afterLast;
    }

    @Override
    public boolean isLast() throws SQLException {
        checkOpen();
        boolean hasMore = useBufferedFirst || rowIterator.hasNext();
        return streamRowNum > 0 && !afterLast && (!hasFilterQuota() || !hasMore);
    }

    @Override
    public boolean wasNull() {
        return wasNull;
    }

    @Override
    public int getRow() {
        return streamRowNum;
    }

    @Override
    public int findColumn(String columnLabel) throws SQLException {
        checkOpen();
        return getSheetColumnNamed(columnLabel);
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        return valueAt(columnIndex);
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        return val != null ? String.valueOf(val) : null;
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        return val instanceof Number ? ((Number) val).doubleValue() : 0d;
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        return (float) getDouble(columnIndex);
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        return (int) getDouble(columnIndex);
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        return (long) getDouble(columnIndex);
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        return (short) getDouble(columnIndex);
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        return (byte) getDouble(columnIndex);
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        return val instanceof Number ? BigDecimal.valueOf(((Number) val).doubleValue()) : null;
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        return val instanceof Boolean && (Boolean) val;
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        return val instanceof Date ? (Date) val : null;
    }

    @Override
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        Object val = valueAt(columnIndex);
        if (val instanceof Timestamp) {
            return (Timestamp) val;
        }
        return val instanceof Date ? new Timestamp(((Date) val).getTime()) : null;
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        currentRow = null;
        bufferedFirstData = null;
        if (statement != null && !statement.isClosed() && statement.isCloseOnCompletion()) {
            statement.close();
        }
        statement = null;
    }

    private static final class RowMetaData extends AbstractXlsResultSetMetaData {
        private RowMetaData(Object[] header, Object[] sample, int firstColOffset) {
            for (int c = firstColOffset; c < header.length; c++) {
                String name = header[c] != null ? String.valueOf(header[c]) : "";
                if (!name.isEmpty()) {
                    columnNames.add(uniqueColumnName(columnNames, name));
                }
            }
            for (int i = 0; i < columnNames.size(); i++) {
                int idx = i + firstColOffset;
                Object val = sample != null && idx < sample.length ? sample[idx] : null;
                columnTypeMap.put(i + 1, inferSqlType(val));
            }
        }

        /** Maps a streaming cell value to its corresponding {@link Types} constant. */
        static int inferSqlType(Object value) {
            if (value instanceof Number) {
                return Types.DOUBLE;
            }
            if (value instanceof Date || value instanceof Timestamp) {
                return Types.DATE;
            }
            if (value instanceof Boolean) {
                return Types.BOOLEAN;
            }
            return Types.VARCHAR;
        }
    }
}
