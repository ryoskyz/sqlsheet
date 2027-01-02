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

import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Types;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.function.IntFunction;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;

/** Shared {@link ResultSetMetaData} base class for in-memory and streaming result sets. */
public abstract class AbstractXlsResultSetMetaData implements ResultSetMetaData {

    /**
     * A map between the code ID and the type name.
     */
    public static final Map<Integer, String> COLUMN_TYPE_NAMES = Collections.unmodifiableMap(
            Map.of(
                    Types.VARCHAR, "VARCHAR",
                    Types.DOUBLE, "DOUBLE",
                    Types.DATE, "DATE",
                    Types.BOOLEAN, "BOOLEAN"));

    /**
     * A map between the code ID and the type class.
     */
    public static final Map<Integer, String> COLUMN_TYPE_CLASSES = Collections.unmodifiableMap(
            Map.of(
                    Types.VARCHAR, "java.lang.String",
                    Types.DOUBLE, "java.lang.Double",
                    Types.DATE, "java.sql.Date",
                    Types.BOOLEAN, "java.lang.Boolean"));

    /** Formatter used to extract display text from header cells. */
    protected final DataFormatter formatter = new DataFormatter();
    /** Column header names extracted from the worksheet. */
    protected List<String> columnNames = new ArrayList<>();
    /** Map from 1-based column index to resolved {@link Types} SQL type. */
    protected Map<Integer, Integer> columnTypeMap = new HashMap<>();

    /** Creates an empty metadata holder to be populated by subclasses. */
    protected AbstractXlsResultSetMetaData() {}

    /**
     * Profiles one data row's cell types into {@code columnTypeScan} and updates resolved types.
     *
     * @param columnTypeScan accumulated per-column SQL type counts
     * @param rowIndex current row index used in error messages
     * @param cellProvider supplies the cell for a 1-based column index
     */
    protected void profileRowTypes(
            Map<Integer, Map<Integer, Integer>> columnTypeScan,
            int rowIndex,
            IntFunction<Cell> cellProvider) {
        for (int columnId = 1; columnId <= getColumnCount(); columnId++) {
            Cell cell = cellProvider.apply(columnId);
            int typeCode = resolveSqlType(cell, rowIndex, columnId);
            columnTypeScan
                    .computeIfAbsent(columnId, k -> new HashMap<>())
                    .merge(typeCode, 1, Integer::sum);
        }
        applyColumnTypes(columnTypeScan);
    }

    /**
     * Resolves each column's dominant SQL type from accumulated per-column type counts.
     *
     * @param columnTypeScan map of 1-based column index to observed SQL type counts
     */
    protected void applyColumnTypes(Map<Integer, Map<Integer, Integer>> columnTypeScan) {
        for (Map.Entry<Integer, Map<Integer, Integer>> columnIdEntry : columnTypeScan.entrySet()) {
            int numberOfVarchar = 0;
            int numberOfDouble = 0;
            int numberOfDate = 0;
            int numberOfBoolean = 0;
            for (Map.Entry<Integer, Integer> typeEntry : columnIdEntry.getValue().entrySet()) {
                if (typeEntry.getKey() == Types.VARCHAR) {
                    numberOfVarchar = typeEntry.getValue();
                } else if (typeEntry.getKey() == Types.DOUBLE) {
                    numberOfDouble = typeEntry.getValue();
                } else if (typeEntry.getKey() == Types.DATE) {
                    numberOfDate = typeEntry.getValue();
                } else if (typeEntry.getKey() == Types.BOOLEAN) {
                    numberOfBoolean = typeEntry.getValue();
                }
            }
            int finalColumnType = Types.VARCHAR;
            if (numberOfVarchar == 0) {
                if (numberOfDouble != 0 && numberOfDate == 0 && numberOfBoolean == 0) {
                    finalColumnType = Types.DOUBLE;
                } else if (numberOfDouble == 0 && numberOfDate != 0 && numberOfBoolean == 0) {
                    finalColumnType = Types.DATE;
                } else if (numberOfDouble == 0 && numberOfDate == 0 && numberOfBoolean != 0) {
                    finalColumnType = Types.BOOLEAN;
                }
            }
            columnTypeMap.put(columnIdEntry.getKey(), finalColumnType);
        }
    }

    /**
     * Resolves the JDBC SQL type code for a spreadsheet cell.
     *
     * @param cell cell to inspect (may be {@code null})
     * @param rowIndex row index used in error messages
     * @param columnIndex column index used in error messages
     * @return {@link Types} constant
     */
    public static int resolveSqlType(Cell cell, int rowIndex, int columnIndex) {
        if (cell == null) {
            return Types.NULL;
        }
        CellType excelCellType = cell.getCellType();
        switch (excelCellType) {
            case BOOLEAN:
                return Types.BOOLEAN;
            case STRING:
                return Types.VARCHAR;
            case NUMERIC:
                return DateUtil.isCellDateFormatted(cell) ? Types.DATE : Types.DOUBLE;
            case BLANK:
                return Types.NULL;
            case FORMULA:
                if (cell.getCachedFormulaResultType() == CellType.ERROR) {
                    throw unsupportedExcelType(CellType.ERROR, rowIndex, columnIndex);
                }
                try {
                    cell.getStringCellValue();
                    return Types.VARCHAR;
                } catch (Exception e) {
                    cell.getNumericCellValue();
                    return Types.DOUBLE;
                }
            case ERROR:
            default:
                throw unsupportedExcelType(excelCellType, rowIndex, columnIndex);
        }
    }

    private static RuntimeException unsupportedExcelType(
            CellType excelCellType, int rowIndex, int columnIndex) {
        return new RuntimeException(
                "The ExcelType ( " + excelCellType + " ) is not supported - Cell ("
                        + rowIndex + "," + columnIndex + ")");
    }

    /**
     * Appends a numeric suffix ({@code _1}, {@code _2}, ...) so {@code columnName} is unique within {@code existing}.
     *
     * @param existing column names seen so far
     * @param columnName candidate column name
     * @return unique column name
     */
    public static String uniqueColumnName(List<String> existing, String columnName) {
        String candidate = columnName;
        int suffix = 1;
        while (existing.contains(candidate)) {
            candidate = columnName + "_" + suffix;
            suffix++;
        }
        return candidate;
    }

    /** Returns an unmodifiable view of the resolved column header names. */
    public List<String> getColumnNames() {
        return Collections.unmodifiableList(columnNames);
    }

    @Override
    public int getColumnCount() {
        return columnNames.size();
    }

    @Override
    public String getColumnLabel(int jdbcCol) {
        return columnNames.get(jdbcCol - 1);
    }

    @Override
    public String getColumnName(int jdbcCol) {
        return columnNames.get(jdbcCol - 1);
    }

    @Override
    public String getCatalogName(int arg0) throws SQLException {
        return null;
    }

    @Override
    public String getColumnClassName(int jdbcColumn) throws SQLException {
        return COLUMN_TYPE_CLASSES.get(getColumnType(jdbcColumn));
    }

    @Override
    public int getColumnDisplaySize(int arg0) {
        return 0;
    }

    @Override
    public int getColumnType(int jdbcColumn) throws SQLException {
        return columnTypeMap.getOrDefault(jdbcColumn, Types.VARCHAR);
    }

    @Override
    public String getColumnTypeName(int jdbcColumn) throws SQLException {
        return COLUMN_TYPE_NAMES.get(getColumnType(jdbcColumn));
    }

    @Override
    public int getPrecision(int arg0) throws SQLException {
        return 0;
    }

    @Override
    public int getScale(int arg0) throws SQLException {
        return 0;
    }

    @Override
    public String getSchemaName(int arg0) throws SQLException {
        return null;
    }

    @Override
    public String getTableName(int arg0) throws SQLException {
        return null;
    }

    @Override
    public boolean isAutoIncrement(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isCaseSensitive(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isCurrency(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isDefinitelyWritable(int arg0) throws SQLException {
        return false;
    }

    @Override
    public int isNullable(int arg0) throws SQLException {
        return 0;
    }

    @Override
    public boolean isReadOnly(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isSearchable(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isSigned(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isWritable(int arg0) throws SQLException {
        return false;
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        return false;
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        return null;
    }
}
