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

import java.sql.ParameterMetaData;
import java.sql.SQLException;
import java.sql.Types;

/**
 * Lightweight {@link ParameterMetaData} reporting {@code ?} placeholder counts for prepared SQL statements.
 */
public final class SimpleParameterMetaData implements ParameterMetaData {

    private final int parameterCount;

    /** Creates metadata for the given number of positional {@code ?} parameters. */
    public SimpleParameterMetaData(int parameterCount) {
        if (parameterCount < 0) {
            throw new IllegalArgumentException("parameterCount must not be negative");
        }
        this.parameterCount = parameterCount;
    }

    /**
     * Counts positional {@code ?} placeholders in {@code sql}, ignoring single-quoted strings, double-quoted
     * identifiers, {@code --} line comments, and {@code /* ... *}{@code /} block comments.
     */
    public static int countPlaceholders(String sql) {
        if (sql == null || sql.isEmpty()) {
            return 0;
        }
        int count = 0;
        int len = sql.length();
        int i = 0;
        while (i < len) {
            char ch = sql.charAt(i);
            if (ch == '\'' || ch == '"') {
                i = skipQuoted(sql, i, ch);
            } else if (ch == '-' && i + 1 < len && sql.charAt(i + 1) == '-') {
                i = skipLineComment(sql, i + 2);
            } else if (ch == '/' && i + 1 < len && sql.charAt(i + 1) == '*') {
                i = skipBlockComment(sql, i + 2);
            } else {
                if (ch == '?') {
                    count++;
                }
                i++;
            }
        }
        return count;
    }

    private static int skipQuoted(String sql, int start, char quote) {
        int i = start + 1;
        int len = sql.length();
        while (i < len) {
            if (sql.charAt(i) == quote) {
                if (i + 1 < len && sql.charAt(i + 1) == quote) {
                    i += 2;
                    continue;
                }
                return i + 1;
            }
            i++;
        }
        return len;
    }

    private static int skipLineComment(String sql, int start) {
        int newline = sql.indexOf('\n', start);
        return newline < 0 ? sql.length() : newline + 1;
    }

    private static int skipBlockComment(String sql, int start) {
        int end = sql.indexOf("*/", start);
        return end < 0 ? sql.length() : end + 2;
    }

    private void checkParam(int param) throws SQLException {
        if (param < 1 || param > parameterCount) {
            throw new SQLException(
                    "Parameter index out of range: " + param + " (count=" + parameterCount + ")");
        }
    }

    @Override
    public int getParameterCount() {
        return parameterCount;
    }

    @Override
    public int isNullable(int param) throws SQLException {
        checkParam(param);
        return ParameterMetaData.parameterNullableUnknown;
    }

    @Override
    public boolean isSigned(int param) throws SQLException {
        checkParam(param);
        return false;
    }

    @Override
    public int getPrecision(int param) throws SQLException {
        checkParam(param);
        return 0;
    }

    @Override
    public int getScale(int param) throws SQLException {
        checkParam(param);
        return 0;
    }

    @Override
    public int getParameterType(int param) throws SQLException {
        checkParam(param);
        return Types.OTHER;
    }

    @Override
    public String getParameterTypeName(int param) throws SQLException {
        checkParam(param);
        return "OTHER";
    }

    @Override
    public String getParameterClassName(int param) throws SQLException {
        checkParam(param);
        return Object.class.getName();
    }

    @Override
    public int getParameterMode(int param) throws SQLException {
        checkParam(param);
        return ParameterMetaData.parameterModeIn;
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        if (iface != null && iface.isInstance(this)) {
            return iface.cast(this);
        }
        throw new SQLException("Cannot unwrap to " + iface);
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) {
        return iface != null && iface.isInstance(this);
    }
}
