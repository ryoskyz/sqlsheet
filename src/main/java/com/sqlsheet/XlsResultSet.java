/*
 * Copyright 2012 pcal.net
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

import com.sqlsheet.parser.OrderByItem;
import com.sqlsheet.parser.SelectColumn;
import com.sqlsheet.parser.WherePredicate;
import java.math.BigDecimal;
import java.sql.Date;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.sql.Types;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * SqlSheet implementation of java.sql.ResultSet.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsResultSet extends AbstractXlsResultSet {

    private static final double BAD_DOUBLE = 0;
    private static final String EXPECTED_NUMERIC = "Numeric";
    private final int firstSheetRowOffset;
    private final int firstSheetColOffset;
    private Workbook workbook;
    private FormulaEvaluator evaluator;
    private Sheet sheet;
    private XlsResultSetMetaData metadata;
    private int cursorSheetRow;
    private CellStyle dateStyle;
    private boolean wasNull;
    private int[] rowOrder;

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
        return new SQLException(t.getMessage(), t);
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
    protected AbstractXlsResultSetMetaData resultSetMetaData() {
        return metadata;
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        return metadata;
    }

    private Cell requireOpenCell(int columnIndex) throws SQLException {
        checkOpen();
        return getCell(columnIndex);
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
        Cell cell = requireOpenCell(columnIndex);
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
    public double getDouble(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, "Double") ? cell.getNumericCellValue() : 0d;
    }

    @Override
    public byte getByte(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? Double.valueOf(cell.getNumericCellValue()).byteValue()
                : (byte) 0;
    }

    @Override
    public float getFloat(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? Double.valueOf(cell.getNumericCellValue()).floatValue()
                : 0f;
    }

    @Override
    public int getInt(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? Double.valueOf(cell.getNumericCellValue()).intValue()
                : 0;
    }

    @Override
    public long getLong(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? Double.valueOf(cell.getNumericCellValue()).longValue()
                : 0L;
    }

    @Override
    public Object getObject(int columnIndex) throws SQLException {
        return readObjectOrString(columnIndex, false);
    }

    @Override
    @SuppressWarnings("JavaUtilDate") // JDBC java.sql.Date/Timestamp require epoch millis
    public Timestamp getTimestamp(int columnIndex) throws SQLException {
        java.util.Date date = (java.util.Date) getObject(columnIndex);
        if (date == null) {
            wasNull = true;
            return null;
        }
        return new Timestamp(date.getTime());
    }

    @Override
    public short getShort(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? Double.valueOf(cell.getNumericCellValue()).shortValue()
                : (short) 0;
    }

    @Override
    public String getString(int columnIndex) throws SQLException {
        return (String) readObjectOrString(columnIndex, true);
    }

    private Object readObjectOrString(int columnIndex, boolean asString) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        int columnType = metadata.getColumnType(columnIndex);
        try {
            if (cell == null || cell.getCellType().equals(CellType.BLANK)) {
                wasNull = true;
                return null;
            }
            if (cell.getCellType() == CellType.FORMULA) {
                return evaluateFormulaValue(cell, columnIndex, columnType, asString);
            }
            Object value = readCellValue(cell, getCurrentRow(), columnIndex, columnType, asString);
            wasNull = value == null;
            return value;
        } catch (Exception e) {
            throw wrapped(e);
        }
    }

    private Object evaluateFormulaValue(
            Cell cell, int columnIndex, int columnType, boolean asString) throws SQLException {
        switch (evaluator.evaluateFormulaCell(cell)) {
            case BOOLEAN:
                if (asString) {
                    if (columnType == Types.VARCHAR || columnType == Types.BOOLEAN) {
                        wasNull = false;
                        return Boolean.toString(cell.getBooleanCellValue());
                    }
                    throw typeMismatch(getCurrentRow(), columnIndex, "boolean", columnType);
                }
                wasNull = false;
                return cell.getBooleanCellValue();
            case NUMERIC:
                if (asString) {
                    if (DateUtil.isCellDateFormatted(cell)) {
                        wasNull = false;
                        return toSqlDate(cell).toString();
                    }
                    wasNull = false;
                    return new BigDecimal(
                            Double.valueOf(cell.getNumericCellValue()).toString(),
                            CTX_NN_15_EVEN)
                            .toPlainString();
                }
                wasNull = false;
                return cell.getNumericCellValue();
            case STRING:
                if (asString && columnType != Types.VARCHAR) {
                    throw typeMismatch(getCurrentRow(), columnIndex, "string cell", columnType);
                }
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
                wasNull = asString;
                return null;
        }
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

    /** Applies an in-memory {@code ORDER BY} remapping without mutating the underlying sheet. */
    void applyOrderBy(List<OrderByItem> orderBy) throws SQLException {
        applyQuery(null, Collections.emptyList(), orderBy);
    }

    /** Applies non-mutating {@code WHERE} filtering and {@code ORDER BY} row-index remapping. */
    void applyQuery(WherePredicate where, List<Object> params, List<OrderByItem> orderBy)
            throws SQLException {
        applyQuery(where, params, orderBy, -1, 0);
    }

    /** Applies non-mutating {@code WHERE}, {@code ORDER BY}, {@code LIMIT}, and {@code OFFSET}. */
    void applyQuery(
            WherePredicate where,
            List<Object> params,
            List<OrderByItem> orderBy,
            int limit,
            int offset)
            throws SQLException {
        applyQuery(where, params, orderBy, limit, offset, false, Collections.emptyList());
    }

    /** Applies non-mutating {@code WHERE}, {@code DISTINCT}, {@code ORDER BY}, {@code LIMIT}, and {@code OFFSET}. */
    void applyQuery(
            WherePredicate where,
            List<Object> params,
            List<OrderByItem> orderBy,
            int limit,
            int offset,
            boolean distinct,
            List<SelectColumn> projected)
            throws SQLException {
        boolean hasOrder = orderBy != null && !orderBy.isEmpty();
        boolean hasSlice = limit >= 0 || offset > 0;
        if (where == null && !hasOrder && !hasSlice && !distinct) {
            rowOrder = null;
            return;
        }
        int colCount = metadata.getColumnCount();
        Map<String, Integer> exprCols = new HashMap<>(resolveWhereColumns(where, colCount));
        int[] sortCols = hasOrder ? new int[orderBy.size()] : new int[0];
        for (int i = 0; i < sortCols.length; i++) {
            OrderByItem item = orderBy.get(i);
            if (item.getExpression() != null) {
                sortCols[i] = -1;
                for (String ref : item.getExpression().getReferencedColumns()) {
                    exprCols.put(ref, resolveColumnIndex(ref, colCount, "ORDER BY"));
                }
            } else {
                sortCols[i] = resolveOrderByColumn(item, colCount, projected);
            }
        }

        List<Integer> rowIndices = collectMatchingRows(where, exprCols, params);
        if (distinct) {
            rowIndices = deduplicateRows(
                    rowIndices, projected, exprCols, params, colCount);
        }
        if (hasOrder) {
            rowIndices.sort((r1, r2) -> compareRows(r1, r2, sortCols, orderBy, exprCols, params));
        }
        int fromIndex = Math.min(Math.max(offset, 0), rowIndices.size());
        int remaining = rowIndices.size() - fromIndex;
        int count = limit >= 0 ? Math.min(limit, remaining) : remaining;
        rowOrder = new int[count];
        for (int i = 0; i < count; i++) {
            rowOrder[i] = rowIndices.get(fromIndex + i);
        }
    }

    private int[] allColumnIndices(int colCount) {
        int[] all = new int[colCount];
        for (int i = 0; i < colCount; i++) {
            all[i] = i + 1;
        }
        return all;
    }

    private List<Integer> deduplicateRows(
            List<Integer> rowIndices,
            List<SelectColumn> projected,
            Map<String, Integer> exprCols,
            List<Object> params,
            int colCount)
            throws SQLException {
        boolean hasProjected = projected != null && !projected.isEmpty();
        int keyCount = hasProjected ? projected.size() : colCount;
        int[] keyCols = hasProjected ? new int[keyCount] : allColumnIndices(colCount);
        if (hasProjected) {
            for (int i = 0; i < keyCount; i++) {
                SelectColumn sel = projected.get(i);
                if (sel.getExpression() != null) {
                    keyCols[i] = -1;
                    for (String ref : sel.getExpression().getReferencedColumns()) {
                        exprCols.put(ref, resolveColumnIndex(ref, colCount, "SELECT"));
                    }
                } else {
                    keyCols[i] = resolveColumnIndex(sel.getColumnName(), colCount, "SELECT");
                }
            }
        }
        Set<List<Object>> seen = new LinkedHashSet<>();
        List<Integer> unique = new ArrayList<>();
        for (int rowIdx : rowIndices) {
            Row row = sheet.getRow(rowIdx);
            List<Object> key = new ArrayList<>(keyCount);
            for (int i = 0; i < keyCount; i++) {
                if (keyCols[i] < 0) {
                    key.add(evalExprOnRow(projected.get(i).getExpression(), row, exprCols, params));
                } else {
                    key.add(readSortableValue(row, keyCols[i]));
                }
            }
            if (seen.add(key)) {
                unique.add(rowIdx);
            }
        }
        return unique;
    }

    private Object evalExprOnRow(
            WherePredicate.ValueExpr expr,
            Row row,
            Map<String, Integer> exprCols,
            List<Object> params)
            throws SQLException {
        return expr.evaluate(col -> readSortableValue(row, exprCols.get(col)), params);
    }

    /** Updates all rows matching {@code where} and returns the affected row count. */
    int updateRows(
            List<String> columns,
            List<Object> values,
            List<Integer> valueParamIndices,
            WherePredicate where,
            List<Object> params)
            throws SQLException {
        int colCount = metadata.getColumnCount();
        int[] targetCols = new int[columns.size()];
        Object[] resolvedValues = new Object[values.size()];
        for (int i = 0; i < columns.size(); i++) {
            targetCols[i] = resolveColumnIndex(columns.get(i), colCount, "UPDATE");
            int paramIdx = valueParamIndices.get(i);
            if (paramIdx >= 0) {
                if (params == null || paramIdx >= params.size()) {
                    throw new SQLException("Missing parameter at index " + (paramIdx + 1));
                }
                resolvedValues[i] = params.get(paramIdx);
            } else {
                resolvedValues[i] = values.get(i);
            }
        }
        List<Integer> matching =
                collectMatchingRows(where, resolveWhereColumns(where, colCount), params);
        rowOrder = null;
        for (int rowIdx : matching) {
            cursorSheetRow = rowIdx;
            for (int i = 0; i < targetCols.length; i++) {
                updateObject(targetCols[i], resolvedValues[i]);
            }
        }
        beforeFirst();
        return matching.size();
    }

    /** Deletes all rows matching {@code where} (shifting lower rows up) and returns deleted count. */
    int deleteRows(WherePredicate where, List<Object> params) throws SQLException {
        int colCount = metadata.getColumnCount();
        List<Integer> matching =
                collectMatchingRows(where, resolveWhereColumns(where, colCount), params);
        matching.sort(Collections.reverseOrder());
        rowOrder = null;
        for (int rowIdx : matching) {
            int lastRow = sheet.getLastRowNum();
            Row row = sheet.getRow(rowIdx);
            if (row != null) {
                sheet.removeRow(row);
            }
            if (rowIdx < lastRow) {
                sheet.shiftRows(rowIdx + 1, lastRow, -1);
            }
        }
        beforeFirst();
        return matching.size();
    }

    private List<Integer> collectMatchingRows(
            WherePredicate where, Map<String, Integer> whereCols, List<Object> params)
            throws SQLException {
        List<Integer> rowIndices = new ArrayList<>();
        int lastRow = sheet.getLastRowNum();
        for (int r = firstSheetRowOffset; r <= lastRow; r++) {
            Row row = sheet.getRow(r);
            if (row == null) {
                continue;
            }
            if (where == null
                    || where.evaluate(col -> readSortableValue(row, whereCols.get(col)), params)) {
                rowIndices.add(r);
            }
        }
        return rowIndices;
    }

    private int resolveOrderByColumn(
            OrderByItem item, int colCount, List<SelectColumn> projected) throws SQLException {
        if (item.getColumnIndex() > 0) {
            int idx = item.getColumnIndex();
            if (projected != null && !projected.isEmpty()) {
                if (idx > projected.size()) {
                    throw new SQLException("ORDER BY column index out of range: " + idx);
                }
                SelectColumn target = projected.get(idx - 1);
                if (target.getExpression() != null) {
                    throw new SQLException(
                            "ORDER BY ordinal referencing computed expression is not supported: "
                                    + idx);
                }
                return resolveColumnIndex(target.getColumnName(), colCount, "ORDER BY");
            }
            if (idx > colCount) {
                throw new SQLException("ORDER BY column index out of range: " + idx);
            }
            return idx;
        }
        return resolveColumnIndex(item.getColumn(), colCount, "ORDER BY");
    }

    private int resolveColumnIndex(String target, int colCount, String clause) throws SQLException {
        return resolveClauseColumnIndex(target, colCount, clause);
    }

    private int compareRows(
            int rowIdx1,
            int rowIdx2,
            int[] sortCols,
            List<OrderByItem> items,
            Map<String, Integer> exprCols,
            List<Object> params) {
        Row row1 = sheet.getRow(rowIdx1);
        Row row2 = sheet.getRow(rowIdx2);
        for (int i = 0; i < sortCols.length; i++) {
            OrderByItem item = items.get(i);
            Object v1;
            Object v2;
            if (sortCols[i] < 0) {
                try {
                    v1 = evalExprOnRow(item.getExpression(), row1, exprCols, params);
                    v2 = evalExprOnRow(item.getExpression(), row2, exprCols, params);
                } catch (SQLException e) {
                    throw new IllegalStateException(e);
                }
            } else {
                v1 = readSortableValue(row1, sortCols[i]);
                v2 = readSortableValue(row2, sortCols[i]);
            }
            int cmp = compareValues(v1, v2, item.isAscending(), item.isNullsFirst());
            if (cmp != 0) {
                return cmp;
            }
        }
        return 0;
    }

    private static int compareValues(Object v1, Object v2, boolean asc, boolean nullsFirst) {
        if (v1 == null && v2 == null) {
            return 0;
        }
        if (v1 == null) {
            return nullsFirst ? -1 : 1;
        }
        if (v2 == null) {
            return nullsFirst ? 1 : -1;
        }
        int cmp;
        if (v1 instanceof Double && v2 instanceof Double) {
            cmp = Double.compare((Double) v1, (Double) v2);
        } else if (v1 instanceof Long && v2 instanceof Long) {
            cmp = Long.compare((Long) v1, (Long) v2);
        } else if (v1 instanceof Boolean && v2 instanceof Boolean) {
            cmp = Boolean.compare((Boolean) v1, (Boolean) v2);
        } else if (v1 instanceof String && v2 instanceof String) {
            cmp = ((String) v1).compareTo((String) v2);
        } else {
            cmp = String.valueOf(v1).compareTo(String.valueOf(v2));
        }
        return asc ? cmp : -cmp;
    }

    private Object readSortableValue(Row row, int columnIndex) {
        if (row == null) {
            return null;
        }
        Cell cell = row.getCell((short) (columnIndex + firstSheetColOffset - 1));
        if (cell == null || cell.getCellType() == CellType.BLANK) {
            return null;
        }
        if (cell.getCellType() == CellType.FORMULA) {
            try {
                CellValue evaluated = evaluator.evaluate(cell);
                if (evaluated == null) {
                    return null;
                }
                return extractFormulaSortable(evaluated, cell);
            } catch (RuntimeException ignored) {
                return null;
            }
        }
        return readComparableCellValue(cell);
    }

    private Object extractFormulaSortable(CellValue evaluated, Cell cell) {
        switch (evaluated.getCellType()) {
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    return Long.valueOf(
                            DateUtil.getLocalDateTime(evaluated.getNumberValue())
                                    .atZone(ZoneId.systemDefault())
                                    .toInstant()
                                    .toEpochMilli());
                }
                return Double.valueOf(evaluated.getNumberValue());
            case BOOLEAN:
                return Boolean.valueOf(evaluated.getBooleanValue());
            case STRING:
                return evaluated.getStringValue();
            default:
                return null;
        }
    }

    private int lastLogicalRow() {
        return rowOrder == null ? sheet.getLastRowNum() : firstSheetRowOffset + rowOrder.length - 1;
    }

    private Row currentRowOrNull() {
        int rowIdx = effectiveRowIndex();
        return rowIdx >= 0 ? sheet.getRow(rowIdx) : null;
    }

    private int effectiveRowIndex() {
        if (rowOrder == null) {
            return cursorSheetRow;
        }
        int pos = cursorSheetRow - firstSheetRowOffset;
        return pos >= 0 && pos < rowOrder.length ? rowOrder[pos] : -1;
    }

    @Override
    public void afterLast() {
        cursorSheetRow = lastLogicalRow() + 1;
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
    public int getFetchSize() {
        return 0;
    }

    @Override
    public void setFetchSize(int rows) {
        // better just ignore it if configuration is not supported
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
        return cursorSheetRow > lastLogicalRow();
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
        return cursorSheetRow == lastLogicalRow();
    }

    @Override
    public boolean last() {
        cursorSheetRow = lastLogicalRow();
        return true;
    }

    @Override
    public boolean next() throws SQLException {
        checkOpen();
        if (isAfterLast()) {
            return false;
        }
        cursorSheetRow++;
        return !isAfterLast() && currentRowOrNull() != null;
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
        rowOrder = null;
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
            cell.setCellValue(((Number) x).doubleValue());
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
        int rowIdx = effectiveRowIndex();
        if (sheet.getRow(rowIdx) == null) {
            sheet.createRow(rowIdx);
        }
        return sheet.getRow(rowIdx);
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
        Row row = currentRowOrNull();

        return row != null ? row.getCell((short) (columnIndex + firstSheetColOffset - 1)) : null;
    }

    private Cell getCell(String columnLabel) throws SQLException {
        Row row = currentRowOrNull();

        return row != null ? row.getCell(getSheetColumnNamed(columnLabel) + firstSheetColOffset)
                : null;
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }

        // help the GC by nulling all objects
        workbook = null;
        evaluator = null;
        sheet = null;
        metadata = null;
        dateStyle = null;
        rowOrder = null;

        if (statement != null && !statement.isClosed() && statement.isCloseOnCompletion()) {
            statement.close();
        }

        statement = null;
    }

    @Override
    public int findColumn(String columnLabel) throws SQLException {
        checkOpen();
        return getSheetColumnNamed(columnLabel);
    }

    @Override
    public BigDecimal getBigDecimal(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC)
                ? BigDecimal.valueOf(cell.getNumericCellValue())
                : null;
    }

    @Override
    public Date getDate(int columnIndex) throws SQLException {
        Cell cell = requireOpenCell(columnIndex);
        return evaluateNumericCell(cell, EXPECTED_NUMERIC) ? toSqlDate(cell) : null;
    }

    @Override
    public boolean wasNull() {
        return wasNull;
    }
}
