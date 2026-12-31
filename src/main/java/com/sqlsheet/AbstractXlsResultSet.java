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

import com.sqlsheet.parser.WherePredicate;
import java.math.BigDecimal;
import java.math.MathContext;
import java.math.RoundingMode;
import java.sql.Date;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Statement;
import java.sql.Timestamp;
import java.sql.Types;
import java.util.Arrays;
import java.util.Calendar;
import java.util.Collections;
import java.util.HashMap;
import java.util.Map;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;

/**
 * Shared base class for workbook and streaming {@link java.sql.ResultSet} implementations.
 */
public abstract class AbstractXlsResultSet implements UnsupportedResultSet {

    /** Precision context used when converting numeric cells to strings or numbers. */
    public static final MathContext CTX_NN_15_EVEN = new MathContext(15, RoundingMode.HALF_EVEN);

    /** Backing JDBC statement that created this result set. */
    protected Statement statement;
    private boolean closed;

    /** Creates a new result set instance. */
    protected AbstractXlsResultSet() {}

    /** Marks the result set as closed and returns {@code true} if it was previously open. */
    protected boolean markClosed() {
        if (closed) {
            return false;
        }
        closed = true;
        return true;
    }

    /** Throws an {@link SQLException} if this result set has already been closed. */
    protected void checkOpen() throws SQLException {
        if (closed) {
            throw new SQLException("ResultSet is closed.");
        }
    }

    @Override
    public boolean isClosed() throws SQLException {
        return closed;
    }

    /** Assigns the backing JDBC statement that created this result set. */
    protected void setStatement(Statement statement) {
        this.statement = statement;
    }

    @Override
    public Statement getStatement() {
        return statement;
    }

    /** Returns the metadata backing this result set. */
    protected abstract AbstractXlsResultSetMetaData resultSetMetaData();

    /** Converts a non-blank, non-formula cell to a comparable scalar value, or {@code null}. */
    protected static Object readComparableCellValue(Cell cell) {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return null;
        }
        CellType type = cell.getCellType();
        if (type == CellType.NUMERIC) {
            if (DateUtil.isCellDateFormatted(cell)) {
                return Long.valueOf(XlsResultSet.toSqlDate(cell).getTime());
            }
            return Double.valueOf(cell.getNumericCellValue());
        }
        if (type == CellType.BOOLEAN) {
            return Boolean.valueOf(cell.getBooleanCellValue());
        }
        if (type == CellType.STRING) {
            return cell.getStringCellValue();
        }
        return null;
    }

    /** Creates an exception indicating that a JDBC operation is not implemented. */
    protected SQLException nyi() {
        return XlsDriver.notSupported();
    }

    /** Finds the 0-based sheet column offset matching the given column label. */
    protected short getSheetColumnNamed(String name) throws SQLException {
        AbstractXlsResultSetMetaData meta = resultSetMetaData();
        int count = meta.getColumnCount();
        for (short i = 0; i < count; i++) {
            String col = meta.getColumnName(i + 1);
            if (col.equalsIgnoreCase(name)) {
                return i;
            }
        }
        throw new SQLException(
                "Column "
                        + name
                        + " not found. Available Columns are "
                        + Arrays.deepToString(meta.getColumnNames().toArray(new String[0])));
    }

    /** Resolves a column label to a 1-based JDBC column index. */
    protected int resolveColumnIndex(String columnLabel) throws SQLException {
        return getSheetColumnNamed(columnLabel) + 1;
    }

    /**
     * Resolves a column name case-insensitively (with underscore-to-space fallback) to a 1-based JDBC column index for
     * the named SQL clause.
     */
    protected int resolveClauseColumnIndex(String target, int colCount, String clause)
            throws SQLException {
        return resolveClauseColumnIndex(resultSetMetaData(), target, colCount, clause);
    }

    /**
     * Resolves a column name case-insensitively (with underscore-to-space fallback) against any
     * {@link ResultSetMetaData} to a 1-based JDBC column index.
     */
    protected static int resolveClauseColumnIndex(
            ResultSetMetaData meta, String target, int colCount, String clause)
            throws SQLException {
        for (int c = 1; c <= colCount; c++) {
            if (meta.getColumnName(c).equalsIgnoreCase(target)) {
                return c;
            }
        }
        String spaced = target.replace('_', ' ');
        for (int c = 1; c <= colCount; c++) {
            if (meta.getColumnName(c).equalsIgnoreCase(spaced)) {
                return c;
            }
        }
        throw new SQLException("Unknown " + clause + " column: " + target);
    }

    /** Resolves all columns referenced by a {@link WherePredicate} to 1-based column indices. */
    protected Map<String, Integer> resolveWhereColumns(WherePredicate where, int colCount)
            throws SQLException {
        if (where == null) {
            return Collections.emptyMap();
        }
        Map<String, Integer> resolved = new HashMap<>();
        for (String col : where.getReferencedColumns()) {
            resolved.put(col, resolveClauseColumnIndex(col, colCount, "WHERE"));
        }
        return Collections.unmodifiableMap(resolved);
    }

    /** Builds a type-mismatch runtime exception for cell conversion errors. */
    protected RuntimeException typeMismatch(
            Object row, int columnIndex, String actual, int columnType) {
        return new RuntimeException(
                "The cell ("
                        + row
                        + ","
                        + columnIndex
                        + ") is a "
                        + actual
                        + " and cannot be cast to ("
                        + AbstractXlsResultSetMetaData.COLUMN_TYPE_NAMES.get(columnType)
                        + ".");
    }

    /**
     * Converts a non-blank, non-formula cell to a typed object or plain string, validating the target SQL column type.
     */
    protected Object readCellValue(
            Cell cell, Object row, int columnIndex, int columnType, boolean asString) {
        switch (cell.getCellType()) {
            case BOOLEAN:
                if (columnType == Types.VARCHAR || columnType == Types.BOOLEAN) {
                    boolean value = cell.getBooleanCellValue();
                    return asString ? Boolean.toString(value) : value;
                }
                throw typeMismatch(row, columnIndex, "boolean", columnType);
            case STRING:
                if (columnType == Types.VARCHAR) {
                    return cell.getStringCellValue();
                }
                throw typeMismatch(row, columnIndex, "string cell", columnType);
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    Date date = XlsResultSet.toSqlDate(cell);
                    return asString ? date.toString() : date;
                }
                if (asString) {
                    return BigDecimal.valueOf(cell.getNumericCellValue())
                            .round(CTX_NN_15_EVEN)
                            .stripTrailingZeros()
                            .toPlainString();
                }
                return new BigDecimal(
                        Double.valueOf(cell.getNumericCellValue()).toString(),
                        CTX_NN_15_EVEN)
                        .doubleValue();
            default:
                return null;
        }
    }

    @Override
    public boolean getBoolean(String columnLabel) throws SQLException {
        return getBoolean(resolveColumnIndex(columnLabel));
    }

    @Override
    public double getDouble(String columnLabel) throws SQLException {
        return getDouble(resolveColumnIndex(columnLabel));
    }

    @Override
    public byte getByte(String columnLabel) throws SQLException {
        return getByte(resolveColumnIndex(columnLabel));
    }

    @Override
    public float getFloat(String columnLabel) throws SQLException {
        return getFloat(resolveColumnIndex(columnLabel));
    }

    @Override
    public int getInt(String columnLabel) throws SQLException {
        return getInt(resolveColumnIndex(columnLabel));
    }

    @Override
    public long getLong(String columnLabel) throws SQLException {
        return getLong(resolveColumnIndex(columnLabel));
    }

    @Override
    public Object getObject(String columnLabel) throws SQLException {
        return getObject(resolveColumnIndex(columnLabel));
    }

    @Override
    public <T> T getObject(int columnIndex, Class<T> type) throws SQLException {
        return type.cast(getObject(columnIndex));
    }

    @Override
    public <T> T getObject(String columnLabel, Class<T> type) throws SQLException {
        return type.cast(getObject(columnLabel));
    }

    @Override
    public Timestamp getTimestamp(String columnLabel) throws SQLException {
        return getTimestamp(resolveColumnIndex(columnLabel));
    }

    @Override
    public short getShort(String columnLabel) throws SQLException {
        return getShort(resolveColumnIndex(columnLabel));
    }

    @Override
    public String getString(String columnLabel) throws SQLException {
        return getString(resolveColumnIndex(columnLabel));
    }

    @Override
    public BigDecimal getBigDecimal(String columnLabel) throws SQLException {
        return getBigDecimal(resolveColumnIndex(columnLabel));
    }

    @Deprecated
    @Override
    public BigDecimal getBigDecimal(int columnIndex, int scale) throws SQLException {
        BigDecimal d = getBigDecimal(columnIndex);
        return d != null ? d.setScale(scale) : null;
    }

    @Deprecated
    @Override
    public BigDecimal getBigDecimal(String columnLabel, int scale) throws SQLException {
        BigDecimal d = getBigDecimal(columnLabel);
        return d != null ? d.setScale(scale) : null;
    }

    @Override
    public Date getDate(String columnLabel) throws SQLException {
        return getDate(resolveColumnIndex(columnLabel));
    }

    @Override
    public Date getDate(int columnIndex, Calendar cal) throws SQLException {
        Date date = getDate(columnIndex);
        if (date == null) {
            return null;
        }
        Calendar calendar = Calendar.getInstance();
        calendar.setTime(date);
        calendar.set(Calendar.HOUR_OF_DAY, cal.get(Calendar.HOUR_OF_DAY));
        calendar.set(Calendar.MINUTE, cal.get(Calendar.MINUTE));
        calendar.set(Calendar.SECOND, cal.get(Calendar.SECOND));
        calendar.set(Calendar.MILLISECOND, cal.get(Calendar.MILLISECOND));
        return new Date(calendar.getTimeInMillis());
    }

    @Override
    public Date getDate(String columnLabel, Calendar cal) throws SQLException {
        return getDate(resolveColumnIndex(columnLabel), cal);
    }
}
