/*
 * Copyright 2012 pcal.net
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

import java.sql.Array;
import java.sql.Blob;
import java.sql.CallableStatement;
import java.sql.Clob;
import java.sql.Connection;
import java.sql.NClob;
import java.sql.PreparedStatement;
import java.sql.SQLClientInfoException;
import java.sql.SQLException;
import java.sql.SQLWarning;
import java.sql.SQLXML;
import java.sql.Savepoint;
import java.sql.Statement;
import java.sql.Struct;
import java.util.Map;
import java.util.Properties;
import java.util.concurrent.Executor;
import org.slf4j.Logger;

/** Shared {@link Connection} base class holding common JDBC stub and default methods. */
public abstract class AbstractXlsConnection implements Connection {

    /** Tracks whether {@link #close()} has been called. */
    private boolean closed;

    /** Creates a new open connection instance. */
    protected AbstractXlsConnection() {}

    /** Returns an integer connection property or {@code defaultValue} if absent. */
    protected static int getIntProperty(
            Properties info, String key, int defaultValue, Logger logger) {
        Object value = info.get(key);
        if (value == null) {
            logger.debug("Key [{}] not present.", key);
            return defaultValue;
        }
        return Integer.parseInt(value.toString());
    }

    /** Marks the connection as closed and returns {@code true} if it was previously open. */
    protected boolean markClosed() {
        if (closed) {
            return false;
        }
        closed = true;
        return true;
    }

    /** Throws an {@link SQLException} if this connection has already been closed. */
    protected void checkOpen() throws SQLException {
        if (closed) {
            throw new SQLException("Connection is closed.");
        }
    }

    @Override
    public boolean isClosed() {
        return closed;
    }

    @Override
    public PreparedStatement prepareStatement(
            String sql, int resultSetType, int resultSetConcurrency) throws SQLException {
        return prepareStatement(sql);
    }

    @Override
    public boolean getAutoCommit() {
        return false;
    }

    @Override
    public void setAutoCommit(boolean autoCommit) throws SQLException {
        throw nyi();
    }

    @Override
    public void setReadOnly(boolean readOnly) throws SQLException {
        checkOpen();
        if (!readOnly && isReadOnly()) {
            throw new SQLException("Cannot disable read-only mode on a read-only connection.");
        }
        if (readOnly && !isReadOnly()) {
            throw nyi();
        }
    }

    @Override
    public String getCatalog() {
        return null;
    }

    @Override
    public void setCatalog(String catalog) throws SQLException {
        throw nyi();
    }

    @Override
    public int getTransactionIsolation() {
        return Connection.TRANSACTION_NONE;
    }

    @Override
    public void setTransactionIsolation(int level) throws SQLException {
        throw nyi();
    }

    @Override
    public SQLWarning getWarnings() {
        return null;
    }

    @Override
    public Map<String, Class<?>> getTypeMap() throws SQLException {
        return null;
    }

    @Override
    public void setTypeMap(Map<String, Class<?>> map) throws SQLException {
        throw nyi();
    }

    @Override
    public void commit() throws SQLException {
        // nothing
    }

    @Override
    public void rollback() throws SQLException {
        // nothing
    }

    @Override
    public void clearWarnings() throws SQLException {
        // nothing
    }

    @Override
    public CallableStatement prepareCall(String sql) throws SQLException {
        throw nyi();
    }

    @Override
    public String nativeSQL(String sql) throws SQLException {
        throw nyi();
    }

    @Override
    public Statement createStatement(int resultSetType, int resultSetConcurrency)
            throws SQLException {
        throw nyi();
    }

    @Override
    public CallableStatement prepareCall(String sql, int resultSetType, int resultSetConcurrency)
            throws SQLException {
        throw nyi();
    }

    @Override
    public int getHoldability() throws SQLException {
        throw nyi();
    }

    @Override
    public void setHoldability(int param) throws SQLException {
        throw nyi();
    }

    @Override
    public CallableStatement prepareCall(String str, int param, int param2, int param3)
            throws SQLException {
        throw nyi();
    }

    @Override
    public PreparedStatement prepareStatement(String str, int param) throws SQLException {
        throw nyi();
    }

    @Override
    public PreparedStatement prepareStatement(String str, int[] values) throws SQLException {
        throw nyi();
    }

    @Override
    public PreparedStatement prepareStatement(String str, String[] str1) throws SQLException {
        throw nyi();
    }

    @Override
    public Clob createClob() throws SQLException {
        throw nyi();
    }

    @Override
    public Blob createBlob() throws SQLException {
        throw nyi();
    }

    @Override
    public NClob createNClob() throws SQLException {
        throw nyi();
    }

    @Override
    public SQLXML createSQLXML() throws SQLException {
        throw nyi();
    }

    @Override
    public boolean isValid(int timeout) throws SQLException {
        if (timeout < 0) {
            throw new SQLException(
                    "Timeout value must not be negative: " + timeout,
                    XlsDriver.SQLSTATE_INVALID_PARAMETER);
        }
        return !isClosed();
    }

    @Override
    public void setClientInfo(String name, String value) throws SQLClientInfoException {
        // nothing
    }

    @Override
    public String getClientInfo(String name) throws SQLException {
        checkOpen();
        return null;
    }

    @Override
    public Properties getClientInfo() throws SQLException {
        checkOpen();
        return new Properties();
    }

    @Override
    public void setClientInfo(Properties properties) throws SQLClientInfoException {
        // nothing
    }

    @Override
    public Array createArrayOf(String typeName, Object[] elements) throws SQLException {
        throw nyi();
    }

    @Override
    public Struct createStruct(String typeName, Object[] attributes) throws SQLException {
        throw nyi();
    }

    @Override
    public PreparedStatement prepareStatement(String str, int param, int param2, int param3)
            throws SQLException {
        throw nyi();
    }

    @Override
    public void releaseSavepoint(Savepoint savepoint) throws SQLException {
        throw nyi();
    }

    @Override
    public void rollback(Savepoint savepoint) throws SQLException {
        throw nyi();
    }

    @Override
    public Savepoint setSavepoint() throws SQLException {
        throw nyi();
    }

    @Override
    public Savepoint setSavepoint(String str) throws SQLException {
        throw nyi();
    }

    @Override
    public Statement createStatement(
            int resultSetType, int resultSetConcurrency, int resultSetHoldability)
            throws SQLException {
        throw nyi();
    }

    /** Creates an exception indicating that a JDBC operation is not implemented. */
    protected SQLException nyi() {
        return XlsDriver.notSupported();
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        throw nyi();
    }

    @Override
    public String getSchema() throws SQLException {
        throw nyi();
    }

    @Override
    public void setSchema(String string) throws SQLException {
        throw nyi();
    }

    @Override
    public void abort(Executor exctr) throws SQLException {
        throw nyi();
    }

    @Override
    public void setNetworkTimeout(Executor exctr, int i) throws SQLException {
        throw nyi();
    }

    @Override
    public int getNetworkTimeout() throws SQLException {
        throw nyi();
    }
}
