/*
 * Copyright 2012 pcal.net
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.InputStream;
import java.io.Reader;
import java.math.BigDecimal;
import java.math.MathContext;
import java.math.RoundingMode;
import java.net.URL;
import java.sql.Array;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.Date;
import java.sql.NClob;
import java.sql.Ref;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.RowId;
import java.sql.SQLException;
import java.sql.SQLWarning;
import java.sql.SQLXML;
import java.sql.Statement;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.ZoneId;
import java.sql.Types;
import java.util.Arrays;
import java.util.Calendar;
import java.util.Map;

/**
 * SqlSheet implementation of java.sql.ResultSet.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsResultSet implements ResultSet {

    /** Precision context used when converting numeric cells to strings or numbers. */
    public static final MathContext CTX_NN_15_EVEN = new MathContext(15, RoundingMode.HALF_EVEN);

    private static final double BAD_DOUBLE = 0;
    private final int firstSheetRowOffset;
    private final int firstSheetColOffset;
    /** Backing JDBC statement that created this result set. */
    protected Statement statement;
    private Workbook workbook;
    private FormulaEvaluator evaluator;
    private Sheet sheet;
    private XlsResultSetMetaData metadata;
    private int cursorSheetRow;
    private CellStyle dateStyle;
    private boolean isClosed;
    private boolean wasNull;

    /** Creates a result set over the given worksheet and header offsets. */
    public XlsResultSet(Workbook wb, Sheet s, int firstSheetRowOffset, int firstSheetColOffset)
            throws SQLException {
        if (s == null) {
            throw new IllegalArgumentException("null sheet");
        }
        if (wb == null) {
            throw new IllegalArgumentException("null workbook");
        }
        workbook = wb;
        sheet = s;

        evaluator = wb.getCreationHelper().createFormulaEvaluator();

        this.firstSheetRowOffset = firstSheetRowOffset;
        this.firstSheetColOffset = firstSheetColOffset;

        cursorSheetRow = this.firstSheetRowOffset - 1;
        metadata = new XlsResultSetMetaData(s, this, firstSheetRowOffset, firstSheetColOffset);
        // set the default date cell format
        dateStyle = workbook.createCellStyle();
        dateStyle.setDataFormat(workbook.createDataFormat().getFormat("yyyy-mm-dd"));
    }

    /** Wraps a throwable in an {@link SQLException} preserving its message and cause. */
    public static SQLException wrapped(Throwable t) {
        SQLException out = new SQLException(t.getMessage(), t);
        return out;
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        return metadata;
    }

    private boolean evaluateNumericCell(Cell cell, String expectedType) throws SQLException {
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            wasNull = true;
            return false;
        }
        if (cell.getCellType() == CellType.FORMULA) {
            switch (evaluator.evaluateFormulaCell(cell)) {
                case NUMERIC:
                    wasNull = false;
                    return true;
                case BOOLEAN:
                    throw new SQLException(
                            "Found a formula returning a Boolean, when a Numeric was expected.");
                case STRING:
                    throw new SQLException(
                            "Found a formula returning a String, when a Numeric was expected.");
                case ERROR:
                    throw new SQLException(
                            "Found a formula returning an Error, when a " + expectedType
                                    + " was expected.\n(" + cell.getErrorCellValue() + ")");
                default:
                    wasNull = true;
                    return false;
            }
        }
        wasNull = false;
        return true;
    }

    @Override
    public boolean getBoolean(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            wasNull = true;
            return false;
        }
        if (cell.getCellType() == CellType.FORMULA) {
            switch (evaluator.evaluateFormulaCell(cell)) {
                case BOOLEAN:
                    wasNull = false;
                    return cell.getBooleanCellValue();
                case NUMERIC:
                    throw new SQLException(
                            "Found a formula returning a Double, when a Boolean was expected.");
                case STRING:
                    throw new SQLException(
                            "Found a formula returning a String, when a Double was expected.");
                case ERROR:
                    throw new SQLException(
                            "Found a formula returning an Error, when a Double was expected.\n("
                                    + cell.getErrorCellValue() + ")");
                default:
                    wasNull = true;
                    return false;
            }
        }
        wasNull = false;
        return cell.getBooleanCellValue();
    }

    @Override
    public boolean getBoolean(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getBoolean(columnIndex);
    }

    @Override
    public double getDouble(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Double") ? cell.getNumericCellValue() : 0d;
    }

    @Override
    public double getDouble(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getDouble(columnIndex);
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? Double.valueOf(cell.getNumericCellValue()).byteValue()
                : (byte) 0;
    }

    @Override
    public byte getByte(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getByte(columnIndex);
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? Double.valueOf(cell.getNumericCellValue()).floatValue()
                : 0f;
    }

    @Override
    public float getFloat(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getFloat(columnIndex);
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? Double.valueOf(cell.getNumericCellValue()).intValue()
                : 0;
    }

    @Override
    public int getInt(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getInt(columnIndex);
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? Double.valueOf(cell.getNumericCellValue()).longValue()
                : 0L;
    }

    @Override
    public long getLong(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getLong(columnIndex);
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        int columnType = metadata.getColumnType(columnIndex);
        try {
            if (cell == null || cell.getCellType().equals(CellType.BLANK)) {
                wasNull = true;
                return null;
            }
            switch (cell.getCellType()) {
                case BOOLEAN:
                    if (columnType == Types.VARCHAR || columnType == Types.BOOLEAN) {
                        wasNull = false;
                        return cell.getBooleanCellValue();
                    } else {
                        throw typeMismatch(columnIndex, "boolean", columnType);
                    }
                case STRING:
                    if (columnType == Types.VARCHAR) {
                        wasNull = false;
                        return cell.getStringCellValue();
                    } else {
                        throw typeMismatch(columnIndex, "string cell", columnType);
                    }
                case NUMERIC:
                    if (DateUtil.isCellDateFormatted(cell)) {
                        wasNull = false;
                        return toSqlDate(cell);
                    } else {
                        wasNull = false;
                        return new BigDecimal(Double.valueOf(cell.getNumericCellValue()).toString(),
                                CTX_NN_15_EVEN)
                                .doubleValue();
                    }
                case FORMULA:
                    switch (evaluator.evaluateFormulaCell(cell)) {
                        // @todo: maybe try to parse the Boolean
                        case BOOLEAN:
                            wasNull = false;
                            return cell.getBooleanCellValue();

                        case NUMERIC:
                            wasNull = false;
                            return cell.getNumericCellValue();

                        // @todo: maybe try to parse the String
                        case STRING:
                            wasNull = false;
                            return cell.getStringCellValue();

                        case BLANK:
                            wasNull = true;
                            return null;

                        case ERROR:
                            throw new SQLException(
                                    "Found a formula returning an Error, when a Numeric was expected.\n("
                                            + cell.getErrorCellValue()
                                            + ")");
                        default:
                            wasNull = false;
                            return null;
                    }
                default:
                    wasNull = true;
                    return null;
            }
        } catch (Exception e) {
            throw wrapped(e);
        }
    }

    @Override
    public Object getObject(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getObject(columnIndex);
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
    @SuppressWarnings("JavaUtilDate") // JDBC java.sql.Date/Timestamp require epoch millis
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        java.util.Date date = (java.util.Date) getObject(columnIndex);
        if (date == null) {
            wasNull = true;
            return null;
        } else {
            return new Timestamp(date.getTime());
        }
    }

    @Override
    public Timestamp getTimestamp(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getTimestamp(columnIndex);
    }

    @Override
    public Timestamp getTimestamp(int columnIndex, Calendar cal) throws SQLException {
        throw nyi();
    }

    @Override
    public Timestamp getTimestamp(String jdbcColumn, Calendar cal) throws SQLException {
        throw nyi();
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? Double.valueOf(cell.getNumericCellValue()).shortValue()
                : (short) 0;
    }

    @Override
    public short getShort(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getShort(columnIndex);
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        int columnType = metadata.getColumnType(columnIndex);
        try {
            if (cell == null || cell.getCellType().equals(CellType.BLANK)) {
                wasNull = true;
                return null;
            }
            switch (cell.getCellType()) {
                case BOOLEAN:
                    if (columnType == Types.VARCHAR || columnType == Types.BOOLEAN) {
                        wasNull = false;
                        return Boolean.toString(cell.getBooleanCellValue());
                    } else {
                        throw typeMismatch(columnIndex, "boolean", columnType);
                    }
                case STRING:
                    if (columnType == Types.VARCHAR) {
                        wasNull = false;
                        return cell.getStringCellValue();
                    } else {
                        throw typeMismatch(columnIndex, "string cell", columnType);
                    }
                case NUMERIC:
                    if (DateUtil.isCellDateFormatted(cell)) {
                        wasNull = false;
                        return toSqlDate(cell).toString();
                    } else {
                        BigDecimal bd = BigDecimal.valueOf(cell.getNumericCellValue())
                                .round(CTX_NN_15_EVEN).stripTrailingZeros();
                        return bd.toPlainString();
                    }
                case FORMULA:
                    switch (evaluator.evaluateFormulaCell(cell)) {
                        case BOOLEAN:
                            if (columnType == Types.VARCHAR || columnType == Types.BOOLEAN) {
                                wasNull = false;
                                return Boolean.toString(cell.getBooleanCellValue());
                            } else {
                                throw typeMismatch(columnIndex, "boolean", columnType);
                            }

                        case NUMERIC:
                            if (DateUtil.isCellDateFormatted(cell)) {
                                wasNull = false;
                                return toSqlDate(cell).toString();
                            } else {
                                wasNull = false;
                                return new BigDecimal(
                                        Double.valueOf(cell.getNumericCellValue()).toString(),
                                        CTX_NN_15_EVEN)
                                        .toPlainString();
                            }

                        case STRING:
                            if (columnType == Types.VARCHAR) {
                                wasNull = false;
                                return cell.getStringCellValue();
                            } else {
                                throw typeMismatch(columnIndex, "string cell", columnType);
                            }
                        case ERROR:
                            throw new SQLException(
                                    "Found a formula returning an Error, when a Numeric was expected.\n("
                                            + cell.getErrorCellValue()
                                            + ")");
                        default:
                            wasNull = true;
                            return null;
                    }
                default:
                    wasNull = true;
                    return null;
            }
        } catch (Exception e) {
            throw wrapped(e);
        }
    }

    @Override
    public String getString(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getString(columnIndex);
    }

    private RuntimeException typeMismatch(int columnIndex, String actual, int columnType) {
        return new RuntimeException(
                "The cell (" + getCurrentRow() + "," + columnIndex + ") is a " + actual
                        + " and cannot be cast to ("
                        + XlsResultSetMetaData.COLUMN_TYPE_NAMES.get(columnType) + ".");
    }

    private void setNumericCell(Cell cell, double value) {
        if (cell != null) {
            cell.setCellValue(value);
        }
    }

    private void setBooleanCell(Cell cell, boolean value) {
        if (cell != null) {
            cell.setCellValue(value);
        }
    }

    @Override
    public void updateBoolean(int columnIndex, boolean x) {
        setBooleanCell(getCell(columnIndex), x);
    }

    @Override
    public void updateBoolean(String jdbcColumn, boolean x) throws SQLException {
        setBooleanCell(getCell(jdbcColumn), x);
    }

    @Override
    public void updateByte(int columnIndex, byte x) {
        setNumericCell(getCell(columnIndex), x);
    }

    @Override
    public void updateByte(String jdbcColumn, byte x) throws SQLException {
        setNumericCell(getCell(jdbcColumn), x);
    }

    @Override
    public void updateDouble(int columnIndex, double x) {
        setNumericCell(getCell(columnIndex), x);
    }

    @Override
    public void updateDouble(String jdbcColumn, double x) throws SQLException {
        setNumericCell(getCell(jdbcColumn), x);
    }

    @Override
    public void updateFloat(int columnIndex, float x) {
        setNumericCell(getCell(columnIndex), x);
    }

    @Override
    public void updateFloat(String jdbcColumn, float x) throws SQLException {
        setNumericCell(getCell(jdbcColumn), x);
    }

    @Override
    public void updateInt(int columnIndex, int x) {
        setNumericCell(getCell(columnIndex), x);
    }

    @Override
    public void updateInt(String jdbcColumn, int x) throws SQLException {
        setNumericCell(getCell(jdbcColumn), x);
    }

    @Override
    public void updateLong(int columnIndex, long x) {
        setNumericCell(getCell(columnIndex), (double) x);
    }

    @Override
    public void updateLong(String jdbcColumn, long x) throws SQLException {
        setNumericCell(getCell(jdbcColumn), (double) x);
    }

    private void setNullCell(Cell cell) {
        if (cell != null) {
            cell.setCellValue((String) null); // REVIEW
        }
    }

    @Override
    public void updateNull(int columnIndex) {
        setNullCell(getCell(columnIndex));
    }

    @Override
    public void updateNull(String jdbcColumn) throws SQLException {
        setNullCell(getCell(jdbcColumn));
    }

    @Override
    public void updateObject(int columnIndex, Object x) throws SQLException {
        updateObject(findOrCreateCell(columnIndex), x);
    }

    @Override
    public void updateObject(String jdbcColumn, Object x) throws SQLException {
        updateObject(findOrCreateCell(jdbcColumn), x);
    }

    @Override
    public void updateShort(int columnIndex, short x) {
        findOrCreateCell(columnIndex).setCellValue(x);
    }

    @Override
    public void updateShort(String jdbcColumn, short x) throws SQLException {
        findOrCreateCell(jdbcColumn).setCellValue(x);
    }

    @Override
    public void updateString(int columnIndex, String x) {
        findOrCreateCell(columnIndex).setCellValue(x);
    }

    @Override
    public void updateString(String jdbcColumn, String x) throws SQLException {
        findOrCreateCell(jdbcColumn).setCellValue(x);
    }

    // ResultSet implementation - everything else
    @Override
    public boolean absolute(int row) {
        cursorSheetRow = (row - 1) + firstSheetRowOffset;
        return true;
    }

    @Override
    public void afterLast() {
        cursorSheetRow = sheet.getLastRowNum() + 1;
    }

    @Override
    public void beforeFirst() {
        cursorSheetRow = firstSheetRowOffset - 1;
    }

    @Override
    public boolean first() {
        cursorSheetRow = firstSheetRowOffset;
        return true;
    }

    @Override
    public int getFetchDirection() {
        return FETCH_UNKNOWN;
    }

    @Override
    public void setFetchDirection(int direction) throws SQLException {
        throw nyi();
    }

    @Override
    public int getFetchSize() {
        return 0;
    }

    @Override
    public void setFetchSize(int rows) {
        // better just ignore it if configuration is not supported
        // throw nyi();
    }

    @Override
    public int getRow() {
        return cursorSheetRow - firstSheetRowOffset + 1;
    }

    @Override
    public int getType() {
        return TYPE_SCROLL_INSENSITIVE;
    }

    @Override
    public boolean isAfterLast() {
        return cursorSheetRow > sheet.getLastRowNum();
    }

    @Override
    public boolean isBeforeFirst() {
        return cursorSheetRow < firstSheetRowOffset;
    }

    @Override
    public boolean isFirst() {
        return cursorSheetRow == firstSheetRowOffset;
    }

    @Override
    public boolean isLast() {
        return cursorSheetRow == sheet.getLastRowNum();
    }

    @Override
    public boolean last() {
        cursorSheetRow = sheet.getLastRowNum();
        return true;
    }

    @Override
    public boolean next() throws SQLException {
        if (isAfterLast()) {
            return false;
        }
        cursorSheetRow++;
        return !isAfterLast() && sheet.getRow(cursorSheetRow) != null;
    }

    @Override
    public boolean previous() {
        if (isBeforeFirst()) {
            return false;
        }
        cursorSheetRow--;
        return isBeforeFirst();
    }

    @Override
    public void moveToInsertRow() {
        for (; true; cursorSheetRow++) {
            Row row = sheet.getRow(cursorSheetRow);
            if (row == null || row.getCell((short) 0) == null) {
                sheet.createRow(cursorSheetRow);
                return;
            }
        }
    }

    @Override
    public void insertRow() {
        cursorSheetRow++;
    }

    private void updateObject(Cell cell, Object x) throws SQLException {
        if (x instanceof String) {
            cell.setCellValue((String) x);
        } else if (x instanceof char[]) {
            cell.setCellValue(new String((char[]) x));
        } else if (x instanceof Double) {
            if (x.equals(Double.NEGATIVE_INFINITY)
                    || x.equals(Double.POSITIVE_INFINITY)
                    || x.equals(Double.NaN)) {
                cell.setCellValue(BAD_DOUBLE);
            } else {
                cell.setCellValue((Double) x);
            }
        } else if (x instanceof Number) {
            cell.setCellValue(((Number) x).doubleValue()); // } else if (x instanceof java.sql.Date)
        } else if (x instanceof java.util.Date) {
            cell.setCellValue(DateUtil.getExcelDate((java.util.Date) x));
            if (dateStyle != null) {
                cell.setCellStyle(dateStyle);
            }
        } else if (x instanceof Boolean) {
            cell.setCellValue((Boolean) x);
        } else if (x == null) {
            cell.setCellValue((String) null);
        } else {
            throw new SQLException(
                    "Unknown value type for ExcelResultSet.updateObject: "
                            + x
                            + " ("
                            + x.getClass().getName()
                            + ")");
        }
    }

    private Row getCurrentRow() {
        if (sheet.getRow(cursorSheetRow) == null) {
            sheet.createRow(cursorSheetRow);
        }
        return sheet.getRow(cursorSheetRow);
    }

    private Cell findOrCreateCell(int jdbcColumn) {
        Cell cell = getCell(jdbcColumn);
        if (cell == null) {
            cell = getCurrentRow().createCell((short) (jdbcColumn + firstSheetColOffset - 1));
        }
        return cell;
    }

    private Cell findOrCreateCell(String jdbcColumn) throws SQLException {
        int col = getSheetColumnNamed(jdbcColumn);
        return findOrCreateCell(col + 1);
    }

    /**
     * Protected because used also in the resultset metadata to scan the column type
     *
     * @param columnIndex The index of the column, starting at 1.
     * @return the Cell
     */
    protected Cell getCell(int columnIndex) {
        Row row = sheet.getRow(cursorSheetRow);

        return row != null ? row.getCell((short) (columnIndex + firstSheetColOffset - 1)) : null;
    }

    private Cell getCell(String columnLabel) throws SQLException {
        Row row = sheet.getRow(cursorSheetRow);

        return row != null ? row.getCell(getSheetColumnNamed(columnLabel) + firstSheetColOffset)
                : null;
    }

    private short getSheetColumnNamed(String name) throws SQLException {
        int count = metadata.getColumnCount();
        for (short i = 0; i < count; i++) {
            String col = metadata.getColumnName(i + 1);
            if (col.equalsIgnoreCase(name)) {
                return i;
            }
        }
        throw new SQLException(
                "Column "
                        + name
                        + " not found. Available Columns are "
                        + Arrays.deepToString(
                                metadata.columnNames
                                        .toArray(new String[metadata.columnNames.size()])));
    }

    private SQLException nyi() {
        return XlsDriver.notSupported();
    }

    @Override
    public void cancelRowUpdates() throws SQLException {
        throw nyi();
    }

    @Override
    public void clearWarnings() throws SQLException {
        throw nyi();
    }

    @Override
    public void close() throws SQLException {
        isClosed = true;

        // help the GC by nulling all objects
        workbook = null;
        evaluator = null;
        sheet = null;
        metadata = null;
        dateStyle = null;

        if (statement != null && !statement.isClosed() && statement.isCloseOnCompletion()) {
            statement.close();
        }

        statement = null;
    }

    @Override
    public void deleteRow() throws SQLException {
        throw nyi();
    }

    @Override
    public int findColumn(String columnLabel) throws SQLException {
        return getSheetColumnNamed(columnLabel);
    }

    @Override
    public Array getArray(int i) throws SQLException {
        throw nyi();
    }

    @Override
    public Array getArray(String colName) throws SQLException {
        throw nyi();
    }

    @Override
    public InputStream getAsciiStream(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public InputStream getAsciiStream(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric")
                ? BigDecimal.valueOf(cell.getNumericCellValue())
                : null;
    }

    @Override
    public BigDecimal getBigDecimal(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getBigDecimal(columnIndex);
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
    public InputStream getBinaryStream(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public InputStream getBinaryStream(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public Blob getBlob(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Blob getBlob(String colName) throws SQLException {
        throw nyi();
    }

    @Override
    public byte[] getBytes(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public byte[] getBytes(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public Reader getCharacterStream(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Reader getCharacterStream(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public Clob getClob(int i) throws SQLException {
        throw nyi();
    }

    @Override
    public Clob getClob(String colName) throws SQLException {
        throw nyi();
    }

    @Override
    public int getConcurrency() throws SQLException {
        throw nyi();
    }

    @Override
    public String getCursorName() throws SQLException {
        throw nyi();
    }

    /** Converts a date-formatted Excel cell to a {@link Date} using {@code java.time}. */
    public static Date toSqlDate(Cell cell) {
        return new Date(
                cell.getLocalDateTimeCellValue()
                        .atZone(ZoneId.systemDefault())
                        .toInstant()
                        .toEpochMilli());
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        Cell cell = getCell(columnIndex);
        return evaluateNumericCell(cell, "Numeric") ? toSqlDate(cell) : null;
    }

    @Override
    public Date getDate(String columnLabel) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getDate(columnIndex);
    }

    @Override
    public Date getDate(int columnIndex, Calendar cal) throws SQLException {
        Date date = getDate(columnIndex);
        if (date == null) {
            return null;
        } else {
            Calendar calendar = Calendar.getInstance();
            calendar.setTime(date);
            calendar.set(Calendar.HOUR_OF_DAY, cal.get(Calendar.HOUR_OF_DAY));
            calendar.set(Calendar.MINUTE, cal.get(Calendar.MINUTE));
            calendar.set(Calendar.SECOND, cal.get(Calendar.SECOND));
            calendar.set(Calendar.MILLISECOND, cal.get(Calendar.MILLISECOND));
            return new Date(calendar.getTimeInMillis());
        }
    }

    @Override
    public Date getDate(String columnLabel, Calendar cal) throws SQLException {
        int columnIndex = getSheetColumnNamed(columnLabel) + 1;
        return getDate(columnIndex, cal);
    }

    @Override
    public Object getObject(int columnIndex, Map<String, Class<?>> map) throws SQLException {
        throw nyi();
    }

    @Override
    public Object getObject(String colName, Map<String, Class<?>> map) throws SQLException {
        throw nyi();
    }

    @Override
    public Ref getRef(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Ref getRef(String colName) throws SQLException {
        throw nyi();
    }

    @Override
    public Statement getStatement() {
        return statement;
    }

    @Override
    public Time getTime(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Time getTime(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public Time getTime(int columnIndex, Calendar cal) throws SQLException {
        throw nyi();
    }

    @Override
    public Time getTime(String jdbcColumn, Calendar cal) throws SQLException {
        throw nyi();
    }

    @Override
    public URL getURL(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public URL getURL(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Deprecated
    @Override
    public InputStream getUnicodeStream(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Deprecated
    @Override
    public InputStream getUnicodeStream(String jdbcColumn) throws SQLException {
        throw nyi();
    }

    @Override
    public SQLWarning getWarnings() throws SQLException {
        throw nyi();
    }

    @Override
    public void moveToCurrentRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void refreshRow() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean relative(int rows) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean rowDeleted() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean rowInserted() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean rowUpdated() throws SQLException {
        throw nyi();
    }

    @Override
    public void updateArray(int columnIndex, Array x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateArray(String jdbcColumn, Array x) throws SQLException {
        throw nyi();
    }

    @Override
    public RowId getRowId(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public RowId getRowId(String columnLabel) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateRowId(int columnIndex, RowId x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateRowId(String columnLabel, RowId x) throws SQLException {
        throw nyi();
    }

    @Override
    public int getHoldability() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean isClosed() throws SQLException {
        return isClosed;
    }

    @Override
    public void updateNString(int columnIndex, String nString) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNString(String columnLabel, String nString) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(int columnIndex, NClob nClob) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(String columnLabel, NClob nClob) throws SQLException {
        throw nyi();
    }

    @Override
    public NClob getNClob(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public NClob getNClob(String columnLabel) throws SQLException {
        throw nyi();
    }

    @Override
    public SQLXML getSQLXML(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public SQLXML getSQLXML(String columnLabel) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateSQLXML(int columnIndex, SQLXML xmlObject) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateSQLXML(String columnLabel, SQLXML xmlObject) throws SQLException {
        throw nyi();
    }

    @Override
    public String getNString(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public String getNString(String columnLabel) throws SQLException {
        throw nyi();
    }

    @Override
    public Reader getNCharacterStream(int columnIndex) throws SQLException {
        throw nyi();
    }

    @Override
    public Reader getNCharacterStream(String columnLabel) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNCharacterStream(int columnIndex, Reader x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNCharacterStream(String columnLabel, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(int columnIndex, InputStream x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(int columnIndex, InputStream x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(int columnIndex, Reader x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(String columnLabel, InputStream x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(String columnLabel, InputStream x, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(String columnLabel, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(int columnIndex, InputStream inputStream, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(String columnLabel, InputStream inputStream, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(int columnIndex, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(String columnLabel, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(int columnIndex, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(String columnLabel, Reader reader, long length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNCharacterStream(int columnIndex, Reader x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNCharacterStream(String columnLabel, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(int columnIndex, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(int columnIndex, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(int columnIndex, Reader x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(String columnLabel, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(String columnLabel, InputStream x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(String columnLabel, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(int columnIndex, InputStream inputStream) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(String columnLabel, InputStream inputStream) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(int columnIndex, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(String columnLabel, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(int columnIndex, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNClob(String columnLabel, Reader reader) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(int jdbcColumn, InputStream x, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateAsciiStream(String jdbcColumn, InputStream x, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBigDecimal(int jdbcColumn, BigDecimal x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBigDecimal(String jdbcColumn, BigDecimal x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(int jdbcColumn, InputStream x, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBinaryStream(String jdbcColumn, InputStream x, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(int jdbcColumn, Blob x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBlob(String jdbcColumn, Blob x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBytes(int jdbcColumn, byte[] x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBytes(String jdbcColumn, byte[] x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(int jdbcColumn, Reader x, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateCharacterStream(String jdbcColumn, Reader reader, int length) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(int jdbcColumn, Clob x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateClob(String jdbcColumn, Clob x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDate(int jdbcColumn, Date x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDate(String jdbcColumn, Date x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(int jdbcColumn, Object x, int scale) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(String jdbcColumn, Object x, int scale) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateRef(int jdbcColumn, Ref x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateRef(String jdbcColumn, Ref x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void updateTime(int jdbcColumn, Time x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateTime(String jdbcColumn, Time x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateTimestamp(int jdbcColumn, Timestamp x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateTimestamp(String jdbcColumn, Timestamp x) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean wasNull() {
        return wasNull;
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        throw nyi();
    }
}
