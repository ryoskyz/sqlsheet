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

    /** URL of the Excel workbook backing this streaming connection. */
    public URL xlsFile;
    /** Open streaming workbook instance, if initialized. */
    public Workbook workbook = null;
    /** Connection properties copy supplied when opening the connection. */
    public Properties info;
    private boolean closed;

    /** Creates a streaming connection for the given workbook URL and properties. */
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

    /** Returns an integer connection property or {@code defaultValue} if absent. */
    public int getInt(String key, int defaultValue) {
        Object value = info.get(key);
        if (value == null) {
            LOGGER.fine(String.format("Key [%s] not present.", key));
            return defaultValue;
        }
        return Integer.parseInt(value.toString());
    }

    @Override
    public Statement createStatement() throws SQLException {
        return new XlsStreamStatement(this);
    }

    @Override
    public PreparedStatement prepareStatement(String sql) throws SQLException {
        return new XlsStreamPreparedStatement(this, sql,
                this.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                this.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL));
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
        if (workbook != null) {
            try {
                workbook.close();
            } catch (IOException ignore) {
                // not much we can do here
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
        return true;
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
        return new XlsStreamDatabaseMetaData(this);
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

    /** Returns the underlying streaming workbook instance. */
    public Workbook getWorkBook() {
        return workbook;
    }
}
