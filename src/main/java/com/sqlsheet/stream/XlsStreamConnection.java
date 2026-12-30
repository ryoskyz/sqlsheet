/*
 * Copyright 2012 sqlsheet.googlecode.com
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

import com.github.pjfanning.xlsx.StreamingReader;
import com.sqlsheet.XlsDriver;
import org.apache.poi.ss.usermodel.Workbook;

import java.io.IOException;
import java.io.InputStream;
import java.net.URL;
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

import static com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL;
import static com.sqlsheet.XlsStatement.DEFAULT_HEADLINE;

/**
 * SqlSheet implementation of java.sql.Connection which uses steaming over XLS
 *
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsStreamConnection implements Connection {
    private static final Logger LOGGER = Logger.getLogger(XlsStreamConnection.class.getName());

    public URL xlsFile;
    public Workbook workbook = null;
    public Properties info;
    private boolean closed;

    public XlsStreamConnection(URL xlsFile, Properties info) throws IOException {
        this.xlsFile = xlsFile;
        this.info = new Properties();
        if (info != null) {
            this.info.putAll(info);
        }

        org.apache.poi.openxml4j.util.ZipInputStreamZipEntrySource
                .setThresholdBytesForTempFiles(16384); // 16KB
        org.apache.poi.openxml4j.opc.ZipPackage.setUseTempFilePackageParts(true);

        try (InputStream is = XlsDriver.openAllowedStream(xlsFile)) {
            workbook = StreamingReader
                    .builder()
                    .rowCacheSize(100)
                    .bufferSize(4096)
                    .open(is);
        }
    }

    public int getInt(String key, int defaultValue) {
        Object value = info.get(key);
        if (value == null) {
            LOGGER.fine(String.format("Key [%s] not present.", key));
            return defaultValue;
        }
        return Integer.parseInt(value.toString());
    }

    public Statement createStatement() throws SQLException {
        return new XlsStreamStatement(this);
    }

    public PreparedStatement prepareStatement(String sql) throws SQLException {
        return new XlsStreamPreparedStatement(this, sql,
                this.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                this.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL));
    }

    public PreparedStatement prepareStatement(String sql, int resultSetType,
            int resultSetConcurrency)
            throws SQLException {
        return prepareStatement(sql);
    }

    public void close() throws SQLException {
        if (closed) {
            return;
        }
        closed = true;
        if (workbook != null) {
            try {
                workbook.close();
            } catch (IOException ignore) {
                // not much we can do here
            }
        }
    }

    public boolean getAutoCommit() {
        return false;
    }

    public void setAutoCommit(boolean autoCommit) throws SQLException {
        throw nyi();
    }

    public boolean isClosed() {
        return closed;
    }

    public boolean isReadOnly() {
        return true;
    }

    public void setReadOnly(boolean readOnly) throws SQLException {
        throw nyi();
    }

    public String getCatalog() {
        return null;
    }

    public void setCatalog(String catalog) throws SQLException {
        throw nyi();
    }

    public int getTransactionIsolation() {
        return Connection.TRANSACTION_NONE;
    }

    public void setTransactionIsolation(int level) throws SQLException {
        throw nyi();
    }

    public SQLWarning getWarnings() {
        return null;
    }

    public Map<String, Class<?>> getTypeMap() throws SQLException {
        return null;
    }

    public void setTypeMap(Map<String, Class<?>> map) throws SQLException {
        throw nyi();
    }

    public void commit() throws SQLException {
        // nothing
    }

    public void rollback() throws SQLException {
        // nothing
    }

    public void clearWarnings() throws SQLException {
        // nothing
    }

    public DatabaseMetaData getMetaData() throws SQLException {
        try {
            return new XlsStreamDatabaseMetaData(this);
        } catch (IOException ex) {
            throw new SQLException("IO Error", ex);
        }
    }

    public CallableStatement prepareCall(String sql) throws SQLException {
        throw nyi();
    }

    public String nativeSQL(String sql) throws SQLException {
        throw nyi();
    }

    public Statement createStatement(int resultSetType, int resultSetConcurrency)
            throws SQLException {
        throw nyi();
    }

    public CallableStatement prepareCall(String sql, int resultSetType, int resultSetConcurrency)
            throws SQLException {
        throw nyi();
    }

    public int getHoldability() throws SQLException {
        throw nyi();
    }

    public void setHoldability(int param) throws SQLException {
        throw nyi();
    }

    public CallableStatement prepareCall(String str, int param, int param2, int param3)
            throws SQLException {
        throw nyi();
    }

    public PreparedStatement prepareStatement(String str, int param) throws SQLException {
        throw nyi();
    }

    public PreparedStatement prepareStatement(String str, int[] values) throws SQLException {
        throw nyi();
    }

    public PreparedStatement prepareStatement(String str, String[] str1) throws SQLException {
        throw nyi();
    }

    public Clob createClob() throws SQLException {
        throw nyi();
    }

    public Blob createBlob() throws SQLException {
        throw nyi();
    }

    public NClob createNClob() throws SQLException {
        throw nyi();
    }

    public SQLXML createSQLXML() throws SQLException {
        throw nyi();
    }

    public boolean isValid(int timeout) throws SQLException {
        throw nyi();
    }

    public void setClientInfo(String name, String value) throws SQLClientInfoException {
        // nothing
    }

    public String getClientInfo(String name) throws SQLException {
        throw nyi();
    }

    public Properties getClientInfo() throws SQLException {
        throw nyi();
    }

    public void setClientInfo(Properties properties) throws SQLClientInfoException {
        // nothing
    }

    public Array createArrayOf(String typeName, Object[] elements) throws SQLException {
        throw nyi();
    }

    public Struct createStruct(String typeName, Object[] attributes) throws SQLException {
        throw nyi();
    }

    public PreparedStatement prepareStatement(String str, int param, int param2, int param3)
            throws SQLException {
        throw nyi();
    }

    public void releaseSavepoint(Savepoint savepoint) throws SQLException {
        throw nyi();
    }

    public void rollback(Savepoint savepoint) throws SQLException {
        throw nyi();
    }

    public Savepoint setSavepoint() throws SQLException {
        throw nyi();
    }

    public Savepoint setSavepoint(String str) throws SQLException {
        throw nyi();
    }

    public Statement createStatement(
            int resultSetType, int resultSetConcurrency, int resultSetHoldability)
            throws SQLException {
        throw nyi();
    }

    private SQLException nyi() {
        return new SQLException("NYI");
    }

    public <T> T unwrap(Class<T> iface) throws SQLException {
        throw nyi();
    }

    public boolean isWrapperFor(Class<?> iface) throws SQLException {
        throw nyi();
    }

    public String getSchema() throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    public void setSchema(String string) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    public void abort(Executor exctr) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    public void setNetworkTimeout(Executor exctr, int i) throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    public int getNetworkTimeout() throws SQLException {
        throw new UnsupportedOperationException("Not supported yet.");
    }

    public Workbook getWorkBook() {
        return workbook;
    }
}
