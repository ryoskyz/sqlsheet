/*
 * Copyright 2026 sqlsheet contributors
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

import java.io.IOException;
import java.io.InputStream;
import java.io.Reader;
import java.math.BigDecimal;
import java.net.URL;
import java.sql.Array;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.Date;
import java.sql.NClob;
import java.sql.ParameterMetaData;
import java.sql.PreparedStatement;
import java.sql.Ref;
import java.sql.ResultSetMetaData;
import java.sql.RowId;
import java.sql.SQLException;
import java.sql.SQLXML;
import java.sql.Time;
import java.sql.Timestamp;
import java.util.Calendar;
import java.util.List;

/**
 * Default {@link PreparedStatement} stubs and shared parameter-binding helpers.
 */
public interface UnsupportedPreparedStatement extends PreparedStatement {

    /** Maximum accepted length for {@link #setCharacterStream(int, Reader, int)}. */
    int MAX_CHAR_STREAM_LENGTH = 10 * 1024 * 1024;

    /** Returns the mutable parameter list backing this prepared statement. */
    List<Object> getParameters();

    /** Stores a bound parameter value at the 1-based JDBC parameter index. */
    default void setParameter(int parameterIndex, Object value) throws SQLException {
        if (parameterIndex < 1) {
            throw new SQLException("Parameter index must be >= 1: " + parameterIndex);
        }
        List<Object> parameters = getParameters();
        int zeroBased = parameterIndex - 1;
        while (parameters.size() <= zeroBased) {
            parameters.add(null);
        }
        parameters.set(zeroBased, value);
    }

    @Override
    default void clearParameters() throws SQLException {
        getParameters().clear();
    }

    @Override
    default void setBigDecimal(int arg0, BigDecimal arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setBoolean(int arg0, boolean arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setByte(int arg0, byte arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setDate(int arg0, Date arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setDouble(int arg0, double arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setFloat(int arg0, float arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setInt(int arg0, int arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setLong(int arg0, long arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setNull(int arg0, int arg1) throws SQLException {
        setParameter(arg0, null);
    }

    @Override
    default void setNull(int arg0, int arg1, String arg2) throws SQLException {
        setParameter(arg0, null);
    }

    @Override
    default void setObject(int arg0, Object arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setShort(int arg0, short arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setString(int arg0, String arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setTime(int arg0, Time arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setTimestamp(int arg0, Timestamp arg1) throws SQLException {
        setParameter(arg0, arg1);
    }

    @Override
    default void setCharacterStream(int parameterIndex, Reader reader, int length)
            throws SQLException {
        if (reader == null) {
            setParameter(parameterIndex, null);
            return;
        }
        if (length < 0 || length > MAX_CHAR_STREAM_LENGTH) {
            throw new SQLException("Invalid character stream length: " + length);
        }
        char[] buff = new char[length];
        int totalRead = 0;
        try {
            while (totalRead < length) {
                int read = reader.read(buff, totalRead, length - totalRead);
                if (read < 0) {
                    throw new IOException("Could not read all bytes.");
                }
                totalRead += read;
            }
            setString(parameterIndex, new String(buff));
        } catch (IOException e) {
            throw new SQLException(e.getMessage(), e);
        }
    }

    @Override
    default void addBatch() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setTimestamp(int arg0, Timestamp arg1, Calendar arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setTime(int arg0, Time arg1, Calendar arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setArray(int arg0, Array arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setAsciiStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setDate(int arg0, Date arg1, Calendar arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBytes(int arg0, byte[] arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setClob(int arg0, Clob arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setObject(int arg0, Object arg1, int arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setObject(int arg0, Object arg1, int arg2, int arg3) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setAsciiStream(int parameterIndex, InputStream x, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBinaryStream(int parameterIndex, InputStream x, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setCharacterStream(int parameterIndex, Reader reader, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setAsciiStream(int parameterIndex, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBinaryStream(int parameterIndex, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setCharacterStream(int parameterIndex, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNCharacterStream(int parameterIndex, Reader value) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setClob(int parameterIndex, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBlob(int parameterIndex, InputStream inputStream) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNClob(int parameterIndex, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setRef(int arg0, Ref arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default ParameterMetaData getParameterMetaData() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default ResultSetMetaData getMetaData() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setRowId(int parameterIndex, RowId x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNString(int parameterIndex, String value) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNCharacterStream(int parameterIndex, Reader value, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNClob(int parameterIndex, NClob value) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setClob(int parameterIndex, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBlob(int parameterIndex, InputStream inputStream, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setNClob(int parameterIndex, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setSQLXML(int parameterIndex, SQLXML xmlObject) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBinaryStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setBlob(int arg0, Blob arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setURL(int arg0, URL arg1) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Deprecated
    @Override
    default void setUnicodeStream(int arg0, InputStream arg1, int arg2) throws SQLException {
        throw XlsDriver.notSupported();
    }
}
