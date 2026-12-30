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
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Types;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * SqlSheet implementation of java.sql.ResultSetMetaData.
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsResultSetMetaData implements ResultSetMetaData {

    /**
     * A map between the code ID and the type name
     */
    public final static Map<Integer, String> COLUMN_TYPE_NAMES = Collections.unmodifiableMap(
            Map.of(
                    Types.VARCHAR, "VARCHAR", Types.DOUBLE, "DOUBLE", Types.DATE, "DATE"));
    /**
     * A map between the code ID and the type class
     */
    public final static Map<Integer, String> COLUMN_TYPE_CLASSES = Collections.unmodifiableMap(
            Map.of(
                    Types.VARCHAR, "java.lang.String", Types.DOUBLE, "java.lang.Double",
                    Types.DATE, "java.sql.Date"));

    private final DataFormatter formatter;
    /** Column header names extracted from the worksheet. */
    protected List<String> columnNames;
    /**
     * A map to get consistently the same data type
     */
    Map<Integer, Integer> columnTypeMap = new HashMap<>();

    /** Creates metadata by inspecting column headers and data types from the sheet. */
    @SuppressWarnings("PMD.NPathComplexity")
    public XlsResultSetMetaData(
            Sheet sheet, XlsResultSet resultset, int firstSheetRowOffset, int firstSheetColOffset)
            throws SQLException {

        if (sheet == null) {
            throw new IllegalArgumentException();
        }
        Row row = sheet.getRow(firstSheetRowOffset - 1);
        if (row == null) {
            throw new SQLException("No header row in sheet");
        }
        formatter = new DataFormatter();
        columnNames = new ArrayList<String>();
        for (short c = (short) firstSheetColOffset; c < row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            String columnName = uniqueColumnName(columnNames, formatter.formatCellValue(cell));
            columnNames.add(columnName);
        }

        // Data Type profiling on the whole excel file
        int currentRowNumber = resultset.getRow();

        // A double map to back the relation between the column Id and the count of type
        Map<Integer, Map<Integer, Integer>> columnTypeScan = new HashMap<>();
        while (resultset.next()) {
            for (int columnId = 1; columnId <= getColumnCount(); columnId++) {
                Cell cell = resultset.getCell(columnId);
                int typeCode = resolveSqlType(cell, resultset.getRow(), columnId);
                columnTypeScan
                        .computeIfAbsent(columnId, k -> new HashMap<>())
                        .merge(typeCode, 1, Integer::sum);
            }
            // Retrieve only one type
            for (Map.Entry<Integer, Map<Integer, Integer>> columnIdEntry : columnTypeScan
                    .entrySet()) {
                Integer numberOfVarchar = 0;
                Integer numberOfDouble = 0;
                Integer numberOfDate = 0;
                for (Map.Entry<Integer, Integer> columnIdTypeMap : columnIdEntry.getValue()
                        .entrySet()) {
                    if (columnIdTypeMap.getKey() == Types.VARCHAR) {
                        numberOfVarchar = columnIdTypeMap.getValue();
                    } else if (columnIdTypeMap.getKey() == Types.DOUBLE) {
                        numberOfDouble = columnIdTypeMap.getValue();
                    } else if (columnIdTypeMap.getKey() == Types.DATE) {
                        numberOfDate = columnIdTypeMap.getValue();
                    }
                }
                Integer finalColumnType = null;
                if (numberOfVarchar != 0) {
                    finalColumnType = Types.VARCHAR;
                } else {
                    if (numberOfDouble != 0 && numberOfDate == 0) {
                        finalColumnType = Types.DOUBLE;
                    }
                    if (numberOfDouble == 0 && numberOfDate != 0) {
                        finalColumnType = Types.DATE;
                    }
                }
                if (finalColumnType == null) {
                    finalColumnType = Types.VARCHAR;
                }
                columnTypeMap.put(columnIdEntry.getKey(), finalColumnType);
            }
        }

        // Go back to the current row
        resultset.absolute(currentRowNumber);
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
                try {
                    cell.getStringCellValue();
                    return Types.VARCHAR;
                } catch (Exception e) {
                    cell.getNumericCellValue();
                    return Types.DOUBLE;
                }
            case ERROR:
            default:
                throw new RuntimeException(
                        "The ExcelType ( " + excelCellType + " ) is not supported - Cell ("
                                + rowIndex + "," + columnIndex + ")");
        }
    }

    /**
     * Appends a numeric suffix ({@code _1}, {@code _2}, ...) so {@code columnName} is unique
     * within {@code existing}.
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
