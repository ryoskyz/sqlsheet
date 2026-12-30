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

import java.io.InputStream;
import java.io.Reader;
import java.net.URL;
import java.sql.Array;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.Date;
import java.sql.NClob;
import java.sql.ParameterMetaData;
import java.sql.PreparedStatement;
import java.sql.Ref;
import java.sql.RowId;
import java.sql.SQLException;
import java.sql.SQLXML;
import java.sql.Time;
import java.sql.Timestamp;
import java.util.Calendar;

/**
 * Default {@link PreparedStatement} stubs throwing {@link XlsDriver#notSupported()}.
 */
public interface UnsupportedPreparedStatement extends PreparedStatement {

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
