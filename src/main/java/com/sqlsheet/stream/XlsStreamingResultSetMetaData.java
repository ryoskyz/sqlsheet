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

import com.sqlsheet.AbstractXlsResultSetMetaData;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.util.HashMap;
import java.util.Map;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;

/**
 * Streaming SqlSheet implementation of {@link ResultSetMetaData}.
 *
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsStreamingResultSetMetaData extends AbstractXlsResultSetMetaData {

    /** Creates streaming metadata from column headers and inferred SQL types. */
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
        for (short c = (short) firstSheetColOffset; c < resultset.row.getLastCellNum(); c++) {
            Cell cell = resultset.row.getCell(c);
            String columnName = formatter.formatCellValue(cell);
            if (columnName != null && !columnName.isEmpty()) {
                columnNames.add(uniqueColumnName(columnNames, columnName));
            }
        }

        // Data Type profiling on the first data row in streaming mode
        Map<Integer, Map<Integer, Integer>> columnTypeScan = new HashMap<>();
        if (resultset.next()) {
            for (int columnId = 1; columnId <= getColumnCount(); columnId++) {
                Cell cell = resultset.getCell(columnId);
                int typeCode = resolveSqlType(cell, resultset.getRow(), columnId);
                columnTypeScan
                        .computeIfAbsent(columnId, k -> new HashMap<>())
                        .merge(typeCode, 1, Integer::sum);
            }
            applyColumnTypes(columnTypeScan);
        }
    }
}
