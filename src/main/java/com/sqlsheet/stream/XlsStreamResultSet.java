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

import static com.sqlsheet.XlsResultSet.wrapped;

import com.sqlsheet.AbstractXlsResultSet;
import com.sqlsheet.AbstractXlsResultSetMetaData;
import com.sqlsheet.XlsResultSet;
import com.sqlsheet.parser.WherePredicate;
import java.math.BigDecimal;
import java.sql.Date;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.util.Collections;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

/**
 * SqlSheet implementation of java.sql.ResultSet which uses steaming over XLS
 *
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsStreamResultSet extends AbstractXlsResultSet {

    private final XlsStreamingResultSetMetaData metadata;
    private final int firstSheetColOffset;
    /** Row iterator over the active worksheet. */
    Iterator<Row> iterator;
    /** Current worksheet row positioned by {@link #next()}. */
    Row row = null;
    /** Current 1-based row number in the result set. */
    int rowNum = 0;
    private boolean wasNull;
    /** Tracks whether {@code next()} has exhausted all rows. */
    protected boolean afterLast;
    private WherePredicate wherePredicate;
    private List<Object> whereParams = Collections.emptyList();
    private Map<String, Integer> whereCols = Collections.emptyMap();
    private int limit = -1;
    private int offset;
    private int skipped;
    private int returned;

    /** Creates a streaming result set subclass without a backing POI {@link Sheet}. */
    protected XlsStreamResultSet(int firstSheetColOffset) {
        this.metadata = null;
        this.firstSheetColOffset = firstSheetColOffset;
        this.iterator = Collections.emptyIterator();
    }

    /** Creates a streaming result set over the given sheet and header offsets. */
    public XlsStreamResultSet(Sheet sheet,
            int firstSheetRowOffset, int firstSheetColOffset)
            throws SQLException {

        this.firstSheetColOffset = firstSheetColOffset;
        this.iterator = sheet.rowIterator();
        metadata = new XlsStreamingResultSetMetaData(sheet, this, firstSheetRowOffset,
                firstSheetColOffset);

        // re-init after we iterated behind the header row
        this.iterator = sheet.rowIterator();
        this.rowNum = 0;
        this.afterLast = false;
        for (int i = 0; i < firstSheetRowOffset; i++) {
            row = iterator.next();
        }
    }

    /** Returns the cell at the given 1-based column index in the current row. */
    protected Cell getCell(int columnIndex) {
        return row != null ? row.getCell((short) (columnIndex + firstSheetColOffset - 1)) : null;
    }

    private Cell requireValueCell(int columnIndex) throws SQLException {
        checkOpen();
        Cell cell = getCell(columnIndex);
        if (cell == null || cell.getCellType().equals(CellType.BLANK)) {
            wasNull = true;
            return null;
        }
        if (cell.getCellType().equals(CellType.FORMULA)) {
            throw nyi();
        }
        wasNull = false;
        return cell;
    }

    /** Configures constant-memory {@code WHERE}, {@code LIMIT}, and {@code OFFSET} filtering. */
    void applyFilter(WherePredicate where, List<Object> params, int limitVal, int offsetVal)
            throws SQLException {
        AbstractXlsResultSetMetaData meta = resultSetMetaData();
        this.wherePredicate = where;
        this.whereParams = params != null ? params : Collections.emptyList();
        this.whereCols = resolveWhereColumns(where, meta.getColumnCount());
        this.limit = limitVal;
        this.offset = Math.max(offsetVal, 0);
        this.skipped = 0;
        this.returned = 0;
    }

    /** Returns {@code false} once the {@code LIMIT} quota has been reached. */
    protected boolean hasFilterQuota() {
        return limit < 0 || returned < limit;
    }

    /** Returns the resolved 1-based column index map for the active {@code WHERE} clause. */
    protected Map<String, Integer> getWhereCols() {
        return whereCols;
    }

    /** Evaluates the active {@code WHERE} and {@code OFFSET}/{@code LIMIT} filter on one row. */
    protected boolean acceptFilteredRow(WherePredicate.ColumnResolver resolver)
            throws SQLException {
        if (wherePredicate != null && !wherePredicate.evaluate(resolver, whereParams)) {
            return false;
        }
        if (skipped < offset) {
            skipped++;
            return false;
        }
        returned++;
        return true;
    }

    private Object readFilterCellValue(Row targetRow, int columnIndex) {
        if (targetRow == null) {
            return null;
        }
        return readComparableCellValue(
                targetRow.getCell((short) (columnIndex + firstSheetColOffset - 1)));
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
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? BigDecimal.valueOf(cell.getNumericCellValue()) : null;
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? XlsResultSet.toSqlDate(cell) : null;
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null && cell.getBooleanCellValue();
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? cell.getNumericCellValue() : 0d;
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? Double.valueOf(cell.getNumericCellValue()).byteValue() : (byte) 0;
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? Double.valueOf(cell.getNumericCellValue()).floatValue() : 0f;
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? Double.valueOf(cell.getNumericCellValue()).intValue() : 0;
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? Double.valueOf(cell.getNumericCellValue()).longValue() : 0;
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        checkOpen();
        Cell cell = getCell(columnIndex);
        int columnType = metadata.getColumnType(columnIndex);
        try {
            if (cell == null || cell.getCellType().equals(CellType.BLANK)
                    || cell.getCellType() == CellType.FORMULA) {
                wasNull = true;
                return null;
            }
            Object value = readCellValue(cell, row, columnIndex, columnType, false);
            wasNull = value == null;
            return value;
        } catch (Exception e) {
            throw wrapped(e);
        }
    }

    @Override
    @SuppressWarnings("JavaUtilDate") // JDBC java.sql.Date/Timestamp require epoch millis
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        java.util.Date date = (java.util.Date) getObject(columnIndex);
        return date != null ? new Timestamp(date.getTime()) : null;
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        return cell != null ? Double.valueOf(cell.getNumericCellValue()).shortValue() : 0;
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        Cell cell = requireValueCell(columnIndex);
        if (cell == null) {
            return null;
        }
        int columnType = metadata.getColumnType(columnIndex);
        try {
            return (String) readCellValue(cell, row, columnIndex, columnType, true);
        } catch (Exception e) {
            throw wrapped(e);
        }
    }

    @Override
    public void updateBoolean(int jdbcColumn, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBoolean(String jdbcColumn, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(int jdbcColumn, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(String jdbcColumn, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(int jdbcColumn, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(String jdbcColumn, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(int jdbcColumn, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(String jdbcColumn, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(int jdbcColumn, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(String jdbcColumn, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(int jdbcColumn, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(String jdbcColumn, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(int jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(int jdbcColumn, Object x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(String jdbcColumn, Object x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(int jdbcColumn, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(String jdbcColumn, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(int jdbcColumn, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(String jdbcColumn, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean absolute(int row) throws SQLException {
        return true;
    }

    @Override
    public void afterLast() throws SQLException {
        // nothing
    }

    @Override
    public void beforeFirst() throws SQLException {
        // nothing
    }

    @Override
    public boolean first() throws SQLException {
        return true;
    }

    @Override
    public int getFetchDirection() throws SQLException {
        return FETCH_FORWARD;
    }

    @Override
    public int getFetchSize() throws SQLException {
        return 0;
    }

    @Override
    public void setFetchSize(int rows) throws SQLException {
        throw nyi();
    }

    @Override
    public int getRow() throws SQLException {
        return rowNum;
    }

    @Override
    public int getType() throws SQLException {
        return TYPE_FORWARD_ONLY;
    }

    @Override
    public boolean isAfterLast() throws SQLException {
        checkOpen();
        return afterLast;
    }

    @Override
    public boolean isBeforeFirst() throws SQLException {
        checkOpen();
        return rowNum == 0 && !afterLast;
    }

    @Override
    public boolean isFirst() throws SQLException {
        checkOpen();
        return rowNum == 1 && !afterLast;
    }

    @Override
    public boolean isLast() throws SQLException {
        checkOpen();
        return rowNum > 0 && !afterLast && (!hasFilterQuota() || !iterator.hasNext());
    }

    @Override
    public boolean last() throws SQLException {
        return iterator.hasNext();
    }

    @Override
    public boolean next() throws SQLException {
        checkOpen();
        while (hasFilterQuota() && iterator.hasNext()) {
            row = iterator.next();
            if (acceptFilteredRow(col -> readFilterCellValue(row, whereCols.get(col)))) {
                rowNum++;
                afterLast = false;
                return true;
            }
        }
        row = null;
        afterLast = true;
        return false;
    }

    @Override
    public boolean previous() throws SQLException {
        return false;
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
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        row = null;
    }

    @Override
    protected void setStatement(java.sql.Statement stmt) {
        super.setStatement(stmt);
    }

    @Override
    public int findColumn(String jdbcColumn) throws SQLException {
        checkOpen();
        return getSheetColumnNamed(jdbcColumn);
    }

    @Override
    public boolean wasNull() throws SQLException {
        return wasNull;
    }
}
