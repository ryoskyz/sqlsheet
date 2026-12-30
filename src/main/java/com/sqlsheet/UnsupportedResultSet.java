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
import java.math.BigDecimal;
import java.net.URL;
import java.sql.Array;
import java.sql.Blob;
import java.sql.Clob;
import java.sql.Date;
import java.sql.NClob;
import java.sql.Ref;
import java.sql.ResultSet;
import java.sql.RowId;
import java.sql.SQLException;
import java.sql.SQLWarning;
import java.sql.SQLXML;
import java.sql.Time;
import java.sql.Timestamp;
import java.util.Calendar;
import java.util.Map;

/**
 * Default {@link ResultSet} stubs throwing {@link XlsDriver#notSupported()}.
 */
public interface UnsupportedResultSet extends ResultSet {

    @Override
    default Timestamp getTimestamp(int columnIndex, Calendar cal) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Timestamp getTimestamp(String jdbcColumn, Calendar cal) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void setFetchDirection(int direction) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void cancelRowUpdates() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void clearWarnings() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void deleteRow() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Array getArray(int i) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Array getArray(String colName) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default InputStream getAsciiStream(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default InputStream getBinaryStream(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Blob getBlob(String colName) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default byte[] getBytes(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Reader getCharacterStream(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Clob getClob(int i) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Clob getClob(String colName) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default int getConcurrency() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default String getCursorName() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Object getObject(String colName, Map<String, Class<?>> map) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Ref getRef(String colName) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Time getTime(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Time getTime(String jdbcColumn, Calendar cal) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default URL getURL(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Deprecated
    @Override
    default InputStream getUnicodeStream(String jdbcColumn) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default SQLWarning getWarnings() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void moveToCurrentRow() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void refreshRow() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default boolean relative(int rows) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default boolean rowDeleted() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default boolean rowInserted() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default boolean rowUpdated() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateArray(String jdbcColumn, Array x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default RowId getRowId(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default RowId getRowId(String columnLabel) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateRowId(int columnIndex, RowId x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateRowId(String columnLabel, RowId x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default int getHoldability() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNString(int columnIndex, String nString) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNString(String columnLabel, String nString) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(int columnIndex, NClob nClob) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(String columnLabel, NClob nClob) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default NClob getNClob(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default NClob getNClob(String columnLabel) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default SQLXML getSQLXML(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default SQLXML getSQLXML(String columnLabel) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateSQLXML(int columnIndex, SQLXML xmlObject) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateSQLXML(String columnLabel, SQLXML xmlObject) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default String getNString(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default String getNString(String columnLabel) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Reader getNCharacterStream(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Reader getNCharacterStream(String columnLabel) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNCharacterStream(int columnIndex, Reader x, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(int columnIndex, InputStream x, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(int columnIndex, Reader x, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(int columnIndex, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(String columnLabel, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(int columnIndex, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(String columnLabel, Reader reader, long length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNCharacterStream(int columnIndex, Reader x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNCharacterStream(String columnLabel, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(int columnIndex, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(int columnIndex, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(int columnIndex, Reader x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(String columnLabel, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(String columnLabel, InputStream x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(String columnLabel, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(int columnIndex, InputStream inputStream) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(String columnLabel, InputStream inputStream) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(int columnIndex, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(String columnLabel, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(int columnIndex, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNClob(String columnLabel, Reader reader) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(int jdbcColumn, InputStream x, int length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBigDecimal(int jdbcColumn, BigDecimal x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBigDecimal(String jdbcColumn, BigDecimal x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(int jdbcColumn, InputStream x, int length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(int jdbcColumn, Blob x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(String jdbcColumn, Blob x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBytes(int jdbcColumn, byte[] x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBytes(String jdbcColumn, byte[] x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(int jdbcColumn, Reader x, int length) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(int jdbcColumn, Clob x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateClob(String jdbcColumn, Clob x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateDate(int jdbcColumn, Date x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateDate(String jdbcColumn, Date x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateObject(int jdbcColumn, Object x, int scale) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateObject(String jdbcColumn, Object x, int scale) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateRef(int jdbcColumn, Ref x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateRef(String jdbcColumn, Ref x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateRow() throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateTime(int jdbcColumn, Time x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateTime(String jdbcColumn, Time x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateTimestamp(int jdbcColumn, Timestamp x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateTimestamp(String jdbcColumn, Timestamp x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default <T> T unwrap(Class<T> iface) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default boolean isWrapperFor(Class<?> iface) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default InputStream getAsciiStream(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default InputStream getBinaryStream(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Blob getBlob(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default byte[] getBytes(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Reader getCharacterStream(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Object getObject(int columnIndex, Map<String, Class<?>> map) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Ref getRef(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Time getTime(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default Time getTime(int columnIndex, Calendar cal) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default URL getURL(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Deprecated
    @Override
    default InputStream getUnicodeStream(int columnIndex) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateArray(int columnIndex, Array x) throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateNCharacterStream(String columnLabel, Reader reader, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(int columnIndex, InputStream x, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(String columnLabel, InputStream x, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(String columnLabel, InputStream x, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(String columnLabel, Reader reader, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(int columnIndex, InputStream inputStream, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBlob(String columnLabel, InputStream inputStream, long length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateAsciiStream(String jdbcColumn, InputStream x, int length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateBinaryStream(String jdbcColumn, InputStream x, int length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }

    @Override
    default void updateCharacterStream(String jdbcColumn, Reader reader, int length)
            throws SQLException {
        throw XlsDriver.notSupported();
    }
}