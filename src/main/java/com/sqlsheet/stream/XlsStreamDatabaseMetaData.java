/*
 * Copyright 2020 are.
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

import com.hrakaroo.glob.GlobPattern;
import com.hrakaroo.glob.MatchingEngine;
import com.sqlsheet.AbstractXlsDatabaseMetaData;
import com.sqlsheet.ResultSetImpl;
import com.sqlsheet.XlsDriver;
import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.Arrays;
import java.util.Iterator;
import org.apache.commons.io.FilenameUtils;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * {@link java.sql.DatabaseMetaData} implementation backed by a streaming workbook connection.
 *
 * @author are
 */
public class XlsStreamDatabaseMetaData extends AbstractXlsDatabaseMetaData {

    private final XlsStreamConnection connection;

    /** Creates metadata backed by the given streaming workbook connection. */
    public XlsStreamDatabaseMetaData(XlsStreamConnection connection) {
        this.connection = connection;
    }

    @Override
    protected Workbook getWorkbook() {
        return connection.workbook;
    }

    @Override
    protected String getSchemaBaseName() {
        if (connection.xlsFile != null) {
            return FilenameUtils.getBaseName(connection.xlsFile.getFile());
        }
        String sourceName = connection.getSourceName();
        return sourceName != null ? FilenameUtils.getBaseName(sourceName) : "";
    }

    @Override
    protected int getIntProperty(String key, int defaultValue) {
        return connection.getInt(key, defaultValue);
    }

    @Override
    protected Row[] readHeaderAndFirstDataRow(Sheet sheet, int firstSheetRowOffset) {
        int r = 0;
        Iterator<Row> rowIterator = sheet.rowIterator();
        while (rowIterator.hasNext() && r < firstSheetRowOffset - 1) {
            rowIterator.next();
            r++;
        }
        Row headerRow = rowIterator.hasNext() ? rowIterator.next() : null;
        Row dataRow = headerRow != null && rowIterator.hasNext() ? rowIterator.next() : null;
        return new Row[] {headerRow, dataRow};
    }

    @Override
    public ResultSet getTables(
            String catalog, String schemaPattern, String tableNamePattern, String[] types)
            throws SQLException {
        StreamingRowSource rowSource = connection.getRowSource();
        if (rowSource == null) {
            return super.getTables(catalog, schemaPattern, tableNamePattern, types);
        }
        ResultSetImpl resultSet = tablesResultSet();
        MatchingEngine schemaMatcher = GlobPattern.compile(
                schemaPattern != null ? schemaPattern : "%", '%', '_', GlobPattern.HANDLE_ESCAPES);
        MatchingEngine tableMatcher = GlobPattern.compile(
                tableNamePattern != null ? tableNamePattern : "%",
                '%',
                '_',
                GlobPattern.HANDLE_ESCAPES);
        String fileName = getSchemaBaseName();
        boolean includeTables = types == null || Arrays.asList(types).contains("TABLE");
        if (includeTables && (schemaPattern == null || schemaMatcher.matches(fileName))) {
            for (String tableName : rowSource.getSheetNames()) {
                if (!tableName.startsWith("!") && tableMatcher.matches(tableName)) {
                    resultSet.addRow(
                            null, fileName, tableName, "TABLE", "", null, null, null, null, null);
                }
            }
        }
        return resultSet;
    }

    @Override
    public ResultSet getColumns(
            String catalog, String schemaPattern, String tableNamePattern, String columnNamePattern)
            throws SQLException {
        StreamingRowSource rowSource = connection.getRowSource();
        if (rowSource == null) {
            return super.getColumns(catalog, schemaPattern, tableNamePattern, columnNamePattern);
        }
        ResultSetImpl resultSet = columnsResultSet();
        MatchingEngine schemaMatcher = GlobPattern.compile(
                schemaPattern != null ? schemaPattern : "%", '%', '_', GlobPattern.HANDLE_ESCAPES);
        MatchingEngine tableMatcher = GlobPattern.compile(
                tableNamePattern != null ? tableNamePattern : "%",
                '%',
                '_',
                GlobPattern.HANDLE_ESCAPES);
        MatchingEngine columnMatcher = GlobPattern.compile(
                columnNamePattern != null ? columnNamePattern : "%",
                '%',
                '_',
                GlobPattern.HANDLE_ESCAPES);
        String fileName = getSchemaBaseName();
        int headline = getIntProperty(XlsDriver.HEADLINE, com.sqlsheet.XlsStatement.DEFAULT_HEADLINE);
        int firstCol = getIntProperty(XlsDriver.FIRST_COL, com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL);
        if (schemaPattern == null || schemaMatcher.matches(fileName)) {
            for (String tableName : rowSource.getSheetNames()) {
                if (!tableMatcher.matches(tableName)) {
                    continue;
                }
                try (StreamingRowResultSet rs =
                        new StreamingRowResultSet(rowSource, tableName, headline, firstCol)) {
                    ResultSetMetaData meta = rs.getMetaData();
                    for (int c = 1; c <= meta.getColumnCount(); c++) {
                        String colName = meta.getColumnName(c);
                        if (!columnMatcher.matches(colName)) {
                            continue;
                        }
                        int sqlType = meta.getColumnType(c);
                        addColumnRow(resultSet, fileName, tableName, colName, sqlType, c - 1);
                    }
                }
            }
        }
        return resultSet;
    }

    @Override
    public Connection getConnection() throws SQLException {
        return connection;
    }

    @Override
    public int getDatabaseMajorVersion() throws SQLException {
        return OOXML_MAJOR_VERSION;
    }
}
