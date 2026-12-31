/*
 * Copyright 2026 sqlsheet contributors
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
import java.sql.Statement;

/** Base class for read-only {@link AbstractXlsResultSet} implementations rejecting all {@code update*} mutations. */
abstract class AbstractReadOnlyXlsResultSet extends AbstractXlsResultSet {

    @Override
    public void setStatement(Statement statement) {
        super.setStatement(statement);
    }

    @Override
    public ResultSetMetaData getMetaData() throws SQLException {
        checkOpen();
        return resultSetMetaData();
    }

    @Override
    public int findColumn(String columnLabel) throws SQLException {
        checkOpen();
        return getSheetColumnNamed(columnLabel);
    }

    @Override
    public void moveToInsertRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void insertRow() throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBoolean(int col, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateBoolean(String col, boolean x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(int col, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateByte(String col, byte x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(int col, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateShort(String col, short x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(int col, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateInt(String col, int x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(int col, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateLong(String col, long x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(int col, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateFloat(String col, float x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(int col, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateDouble(String col, double x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(int col) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateNull(String col) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(int col, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateString(String col, String x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(int col, Object x) throws SQLException {
        throw nyi();
    }

    @Override
    public void updateObject(String col, Object x) throws SQLException {
        throw nyi();
    }
}
