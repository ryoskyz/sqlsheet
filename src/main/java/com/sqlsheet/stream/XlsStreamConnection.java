/*
 * Copyright 2012 sqlsheet.googlecode.com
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
package com.sqlsheet.stream;

import com.github.pjfanning.xlsx.StreamingReader;
import com.sqlsheet.AbstractXlsConnection;
import com.sqlsheet.XlsDriver;
import java.io.IOException;
import java.io.InputStream;
import java.net.URL;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Properties;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.apache.poi.ss.usermodel.Workbook;

import static com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL;
import static com.sqlsheet.XlsStatement.DEFAULT_HEADLINE;

/**
 * SqlSheet implementation of {@link Connection} which uses streaming over Excel files.
 *
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsStreamConnection extends AbstractXlsConnection {

    private static final Logger LOGGER = LoggerFactory.getLogger(XlsStreamConnection.class);
    private static final int TEMP_FILE_THRESHOLD_BYTES = 16_384; // 16KB
    private static final int STREAMING_ROW_CACHE_SIZE = 100;
    private static final int STREAMING_BUFFER_SIZE = 4_096;

    /** URL of the Excel workbook backing this streaming connection. */
    public URL xlsFile;
    private final String sourceName;
    private final StreamingRowSource rowSource;
    /** Open streaming workbook instance, if initialized. */
    public Workbook workbook = null;
    /** Connection properties copy supplied when opening the connection. */
    public Properties info;

    /** Creates a streaming connection for the given workbook URL and properties. */
    public XlsStreamConnection(URL xlsFile, Properties info) throws IOException {
        this.xlsFile = xlsFile;
        this.sourceName = xlsFile != null ? xlsFile.getFile() : null;
        this.rowSource = null;
        this.info = copyProperties(info);
        try (InputStream is = XlsDriver.openAllowedStream(xlsFile)) {
            this.workbook = openStreamingWorkbook(is);
        }
    }

    /** Creates a streaming connection from an already opened workbook stream. */
    public XlsStreamConnection(InputStream inputStream, Properties info) throws IOException {
        this(inputStream, null, info);
    }

    /** Creates a streaming connection from an opened stream and logical source name. */
    public XlsStreamConnection(InputStream inputStream, String sourceName, Properties info)
            throws IOException {
        if (inputStream == null) {
            throw new IllegalArgumentException("inputStream must not be null");
        }
        this.xlsFile = null;
        this.sourceName = sourceName;
        this.rowSource = null;
        this.info = copyProperties(info);
        this.workbook = openStreamingWorkbook(inputStream);
    }

    /** Creates a streaming connection backed by a format-independent {@link StreamingRowSource}. */
    public XlsStreamConnection(StreamingRowSource rowSource, String sourceName, Properties info) {
        if (rowSource == null) {
            throw new IllegalArgumentException("rowSource must not be null");
        }
        this.xlsFile = null;
        this.sourceName = sourceName;
        this.rowSource = rowSource;
        this.info = copyProperties(info);
        this.workbook = null;
    }

    /**
     * Returns the backing {@link StreamingRowSource}, or {@code null} for OOXML {@link StreamingReader} connections.
     */
    StreamingRowSource getRowSource() {
        return rowSource;
    }

    /** Returns the logical source filename used for JDBC metadata schema naming. */
    public String getSourceName() {
        return sourceName;
    }

    private static Properties copyProperties(Properties source) {
        Properties copy = new Properties();
        if (source != null) {
            copy.putAll(source);
        }
        return copy;
    }

    private static Workbook openStreamingWorkbook(InputStream inputStream) {
        org.apache.poi.openxml4j.util.ZipInputStreamZipEntrySource
                .setThresholdBytesForTempFiles(TEMP_FILE_THRESHOLD_BYTES);
        org.apache.poi.openxml4j.opc.ZipPackage.setUseTempFilePackageParts(true);
        return StreamingReader
                .builder()
                .rowCacheSize(STREAMING_ROW_CACHE_SIZE)
                .bufferSize(STREAMING_BUFFER_SIZE)
                .open(inputStream);
    }

    /** Returns an integer connection property or {@code defaultValue} if absent. */
    public int getInt(String key, int defaultValue) {
        return getIntProperty(info, key, defaultValue, LOGGER);
    }

    /** Returns the underlying streaming workbook instance. */
    public Workbook getWorkBook() {
        return workbook;
    }

    @Override
    public Statement createStatement() throws SQLException {
        checkOpen();
        return new XlsStreamStatement(this);
    }

    @Override
    public PreparedStatement prepareStatement(String sql) throws SQLException {
        checkOpen();
        return new XlsStreamPreparedStatement(this, sql,
                this.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                this.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL));
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        if (rowSource != null) {
            try {
                rowSource.close();
            } catch (IOException ignore) {
                LOGGER.debug("Failed to close row stream: {}", ignore.getMessage());
            }
        }
        if (workbook != null) {
            try {
                workbook.close();
            } catch (IOException ignore) {
                LOGGER.debug("Failed to close workbook: {}", ignore.getMessage());
            }
        }
    }

    @Override
    public boolean isReadOnly() {
        return true;
    }

    @Override
    public DatabaseMetaData getMetaData() throws SQLException {
        checkOpen();
        return new XlsStreamDatabaseMetaData(this);
    }
}
