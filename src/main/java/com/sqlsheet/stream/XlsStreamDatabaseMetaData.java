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

import com.sqlsheet.AbstractXlsDatabaseMetaData;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.SQLException;
import java.util.Iterator;
import org.apache.commons.io.FilenameUtils;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * {@link DatabaseMetaData} implementation backed by a streaming workbook connection.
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
    public Connection getConnection() throws SQLException {
        return connection;
    }

    @Override
    public int getDatabaseMajorVersion() throws SQLException {
        return 2007;
    }
}
