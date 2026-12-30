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
import java.util.logging.Logger;
import org.apache.poi.ss.usermodel.Workbook;

import static com.sqlsheet.XlsStatement.DEFAULT_FIRST_COL;
import static com.sqlsheet.XlsStatement.DEFAULT_HEADLINE;

/**
 * SqlSheet implementation of {@link Connection} which uses streaming over Excel files.
 *
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsStreamConnection extends AbstractXlsConnection {

    private static final Logger LOGGER = Logger.getLogger(XlsStreamConnection.class.getName());

    /** URL of the Excel workbook backing this streaming connection. */
    public URL xlsFile;
    /** Open streaming workbook instance, if initialized. */
    public Workbook workbook = null;
    /** Connection properties copy supplied when opening the connection. */
    public Properties info;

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

    /** Returns the underlying streaming workbook instance. */
    public Workbook getWorkBook() {
        return workbook;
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
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        if (workbook != null) {
            try {
                workbook.close();
            } catch (IOException ignore) {
                LOGGER.fine("Failed to close workbook: " + ignore.getMessage());
            }
        }
    }

    @Override
    public boolean isReadOnly() {
        return true;
    }

    @Override
    public DatabaseMetaData getMetaData() throws SQLException {
        return new XlsStreamDatabaseMetaData(this);
    }
}
