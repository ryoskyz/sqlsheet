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
package com.sqlsheet.stream;

import com.sqlsheet.XlsResultSetMetaData;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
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
public class XlsStreamingResultSetMetaData implements ResultSetMetaData {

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

    /** Map from 1-based column index to resolved {@link Types} SQL type. */
    Map<Integer, Integer> columnTypeMap = new HashMap<>();

    /** Creates streaming metadata from column headers and inferred SQL types. */
    @SuppressWarnings("PMD.NPathComplexity")
    public XlsStreamingResultSetMetaData(
            Sheet sheet, XlsStreamResultSet resultset, int firstSheetRowOffset,
            int firstSheetColOffset)
            throws SQLException {

        if (sheet == null) {
            throw new IllegalArgumentException();
        }
        if (resultset == null) {
            throw new IllegalArgumentException("resultset must not be null");
        }
        for (int i = 0; i < firstSheetRowOffset; i++) {
            resultset.row = resultset.iterator.next();
        }

        if (resultset.row == null) {
            throw new SQLException("No header row in sheet");
        }
        formatter = new DataFormatter();
        columnNames = new ArrayList<String>();
        for (short c = (short) firstSheetColOffset; c < resultset.row.getLastCellNum(); c++) {
            Cell cell = resultset.row.getCell(c);
            String columnName = formatter.formatCellValue(cell);
            if (columnName != null && !columnName.isEmpty()) {
                columnNames.add(XlsResultSetMetaData.uniqueColumnName(columnNames, columnName));
            }
        }

        // A double map to back the relation between the column Id and the count of type
        Map<Integer, Map<Integer, Integer>> columnTypeScan = new HashMap<>();
        if (resultset.next()) {
            for (int columnId = 1; columnId <= getColumnCount(); columnId++) {
                Cell cell = resultset.getCell(columnId);
                int typeCode = XlsResultSetMetaData.resolveSqlType(
                        cell, resultset.getRow(), columnId);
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
