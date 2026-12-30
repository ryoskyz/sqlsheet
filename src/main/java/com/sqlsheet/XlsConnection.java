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

import org.apache.poi.ss.usermodel.Workbook;

import java.io.BufferedOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.sql.Array;
import java.sql.Blob;
import java.sql.CallableStatement;
import java.sql.Clob;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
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
import java.util.logging.Logger;

/**
 * SqlSheet implementation of java.sql.Connection.
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
class XlsConnection implements Connection {

    private static final Logger LOGGER = Logger.getLogger(XlsConnection.class.getName());
    private final Properties info;
    /** Open POI workbook instance backing this connection. */
    protected Workbook workbook;
    /** Target file for persisting changes, or {@code null} for read-only connections. */
    protected File saveFile;
    private boolean writeRequired;
    private boolean closed;

    /** Creates a read-only connection backed by an open workbook. */
    XlsConnection(Workbook workbook, Properties info) {
        this(workbook, null, info);
    }

    /** Creates a connection backed by an open workbook and optional save target. */
    XlsConnection(Workbook workbook, File saveFile, Properties info) {
        if (workbook == null) {
            throw new IllegalArgumentException("workbook must not be null");
        }
        this.workbook = workbook;
        this.saveFile = saveFile;
        this.info = new Properties();
        if (info != null) {
            this.info.putAll(info);
        }
    }

    /** Returns an integer connection property or {@code defaultValue} if absent. */
    int getInt(String key, int defaultValue) {
        Object value = info.get(key);
        if (value == null) {
            LOGGER.fine(String.format("Key [%s] not present.", key));
            return defaultValue;
        }
        return Integer.parseInt(value.toString());
    }

    /** Returns the underlying POI workbook. */
    Workbook getWorkBook() {
        return workbook;
    }

    @Override
    public Statement createStatement() throws SQLException {
        return new XlsStatement(this);
    }

    @Override
    public PreparedStatement prepareStatement(String sql) throws SQLException {
        return new XlsPreparedStatement(this, sql);
    }

    @Override
    public PreparedStatement prepareStatement(String sql, int resultSetType,
            int resultSetConcurrency)
            throws SQLException {
        return prepareStatement(sql);
    }

    @Override
    public void close() throws SQLException {
        if (closed) {
            return;
        }
        closed = true;
        try {
            if (saveFile != null && writeRequired) {
                try (OutputStream outputStream =
                        new BufferedOutputStream(new FileOutputStream(saveFile))) {
                    workbook.write(outputStream);
                }
            }
        } catch (IOException exception) {
            throw new SQLException("Error while persisting changes.", exception);
        } finally {
            try {
                workbook.close();
            } catch (IOException ignore) {
                LOGGER.fine("Failed to close workbook: " + ignore.getMessage());
            }
        }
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
    public boolean isClosed() {
        return closed;
    }

    @Override
    public boolean isReadOnly() {
        return saveFile == null;
    }

    @Override
    public void setReadOnly(boolean readOnly) throws SQLException {
        throw nyi();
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
    public DatabaseMetaData getMetaData() throws SQLException {
        return new XlsDatabaseMetaData(this);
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
        throw nyi();
    }

    @Override
    public void setClientInfo(String name, String value) throws SQLClientInfoException {
        // nothing
    }

    @Override
    public String getClientInfo(String name) throws SQLException {
        throw nyi();
    }

    @Override
    public Properties getClientInfo() throws SQLException {
        throw nyi();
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

    private SQLException nyi() {
        return new SQLException("NYI");
    }

    @Override
    public <T> T unwrap(Class<T> iface) throws SQLException {
        throw nyi();
    }

    @Override
    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        throw nyi();
    }

    /** Returns whether pending changes must be written back to disk on close. */
    public Boolean getWriteRequired() {
        return writeRequired;
    }

    /** Sets whether pending changes must be written back to disk on close. */
    public void setWriteRequired(Boolean writeRequired) {
        this.writeRequired = writeRequired;
    }

    @Override
    public String getSchema() throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    @Override
    public void setSchema(String string) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    @Override
    public void abort(Executor exctr) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    @Override
    public void setNetworkTimeout(Executor exctr, int i) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    @Override
    public int getNetworkTimeout() throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }
}
