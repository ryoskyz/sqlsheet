/*
 * Copyright (C) 2012 Andreas Reichel <andreas@manticore-projects.com>
 *
 * This program is free software: you can redistribute it and/or modify it under the terms of the GNU General Public
 * License as published by the Free Software Foundation, either version 3 of the License, or (at your option) any later
 * version.
 *
 * This program is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the GNU General Public License for more details.
 *
 * You should have received a copy of the GNU General Public License along with this program. If not, see
 * <http://www.gnu.org/licenses/>.
 */
package com.sqlsheet;

import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.SQLException;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** {@link DatabaseMetaData} implementation backed by an in-memory workbook connection. */
public class XlsDatabaseMetaData extends AbstractXlsDatabaseMetaData {

    private final XlsConnection connection;

    /** Creates metadata backed by the given workbook connection. */
    public XlsDatabaseMetaData(XlsConnection connection) {
        this.connection = connection;
    }

    @Override
    protected Workbook getWorkbook() {
        return connection.workbook;
    }

    @Override
    protected String getSchemaBaseName() {
        String fileName = connection.getSourceBaseName();
        if (fileName.isEmpty()) {
            return "";
        }
        int indexOf = fileName.indexOf('.');
        if (indexOf >= 0) {
            fileName = fileName.substring(0, indexOf);
        }
        return fileName;
    }

    @Override
    protected int getIntProperty(String key, int defaultValue) {
        return connection.getInt(key, defaultValue);
    }

    @Override
    protected Row[] readHeaderAndFirstDataRow(Sheet sheet, int firstSheetRowOffset) {
        int r = firstSheetRowOffset - 1;
        Row headerRow = sheet.getRow(r);
        Row dataRow = headerRow == null ? null : sheet.getRow(r + 1);
        return new Row[] {headerRow, dataRow};
    }

    @Override
    public Connection getConnection() throws SQLException {
        return connection;
    }

    @Override
    public String getDatabaseProductName() throws SQLException {
        return connection.isOdsFormat()
                ? "LibreOffice Calc / OpenDocument Spreadsheet"
                : super.getDatabaseProductName();
    }

    @Override
    public String getDatabaseProductVersion() throws SQLException {
        return connection.isOdsFormat() ? "ODF 1.2" : super.getDatabaseProductVersion();
    }

    @Override
    public int getDatabaseMajorVersion() throws SQLException {
        return connection.workbook instanceof XSSFWorkbook
                ? OOXML_MAJOR_VERSION
                : BIFF_MAJOR_VERSION;
    }
}
