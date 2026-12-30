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

import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.HashMap;
import java.util.Map;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

/**
 * SqlSheet implementation of {@link ResultSetMetaData}.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsResultSetMetaData extends AbstractXlsResultSetMetaData {

    /** Creates metadata by inspecting column headers and data types from the sheet. */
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
        for (short c = (short) firstSheetColOffset; c < row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            columnNames.add(uniqueColumnName(columnNames, formatter.formatCellValue(cell)));
        }

        // Data Type profiling on the whole excel file
        int currentRowNumber = resultset.getRow();
        Map<Integer, Map<Integer, Integer>> columnTypeScan = new HashMap<>();
        while (resultset.next()) {
            for (int columnId = 1; columnId <= getColumnCount(); columnId++) {
                Cell cell = resultset.getCell(columnId);
                int typeCode = resolveSqlType(cell, resultset.getRow(), columnId);
                columnTypeScan
                        .computeIfAbsent(columnId, k -> new HashMap<>())
                        .merge(typeCode, 1, Integer::sum);
            }
            applyColumnTypes(columnTypeScan);
        }

        // Go back to the current row
        resultset.absolute(currentRowNumber);
    }
}
