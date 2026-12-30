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

import com.sqlsheet.ods.OdsCodec;
import com.sqlsheet.vfs.VfsSupport;
import java.io.BufferedOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.Properties;
import java.util.logging.Logger;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * SqlSheet implementation of {@link Connection}.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
class XlsConnection extends AbstractXlsConnection {

    private static final Logger LOGGER = Logger.getLogger(XlsConnection.class.getName());
    private final Properties info;
    private final boolean odsFormat;
    private final boolean readOnlyFormat;
    private final FileObject vfsSaveTarget;
    /** Open POI workbook instance backing this connection. */
    protected Workbook workbook;
    /** Target file for persisting changes, or {@code null} for read-only connections. */
    protected File saveFile;
    private boolean writeRequired;

    /** Creates a read-only connection backed by an open workbook. */
    XlsConnection(Workbook workbook, Properties info) {
        this(workbook, null, null, info, false, false);
    }

    /** Creates a connection backed by an open workbook and optional save target. */
    XlsConnection(Workbook workbook, File saveFile, Properties info) {
        this(workbook, saveFile, null, info, false, false);
    }

    /** Creates a connection backed by an open workbook and a VFS2 save target. */
    XlsConnection(
            Workbook workbook, FileObject vfsSaveTarget, Properties info, boolean odsFormat) {
        this(workbook, null, vfsSaveTarget, info, odsFormat, false);
    }

    /** Creates a connection backed by an open workbook with explicit format read-only flag. */
    XlsConnection(
            Workbook workbook,
            File saveFile,
            FileObject vfsSaveTarget,
            Properties info,
            boolean odsFormat,
            boolean readOnlyFormat) {
        if (workbook == null) {
            throw new IllegalArgumentException("workbook must not be null");
        }
        this.workbook = workbook;
        this.saveFile = saveFile;
        this.vfsSaveTarget = vfsSaveTarget;
        this.odsFormat = odsFormat;
        this.readOnlyFormat = readOnlyFormat;
        this.info = new Properties();
        if (info != null) {
            this.info.putAll(info);
        }
    }

    /** Ensures this connection's format allows write/DDL statements. */
    void requireWritable() throws SQLException {
        if (readOnlyFormat) {
            throw XlsDriver.notSupported();
        }
    }

    /** Returns {@code true} if this connection is backed by an OpenDocument ({@code .ods}) file. */
    boolean isOdsFormat() {
        return odsFormat;
    }

    /** Returns the base filename of the backing target, or {@code ""} for read-only connections. */
    String getSourceBaseName() {
        if (saveFile != null) {
            return saveFile.getName();
        }
        if (vfsSaveTarget != null) {
            return vfsSaveTarget.getName().getBaseName();
        }
        return "";
    }

    /** Returns an integer connection property or {@code defaultValue} if absent. */
    int getInt(String key, int defaultValue) {
        return getIntProperty(info, key, defaultValue, LOGGER);
    }

    /** Returns the underlying POI workbook. */
    Workbook getWorkBook() {
        return workbook;
    }

    @Override
    public Statement createStatement() throws SQLException {
        checkOpen();
        return new XlsStatement(this);
    }

    @Override
    public PreparedStatement prepareStatement(String sql) throws SQLException {
        checkOpen();
        return new XlsPreparedStatement(this, sql);
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        try {
            if (writeRequired) {
                persistWorkbook();
            }
        } catch (IOException exception) {
            throw new SQLException("Error while persisting changes.", exception);
        } finally {
            try {
                workbook.close();
            } catch (IOException ignore) {
                LOGGER.fine("Failed to close workbook: " + ignore.getMessage());
            } finally {
                VfsSupport.closeQuietly(vfsSaveTarget, LOGGER);
            }
        }
    }

    private void persistWorkbook() throws IOException {
        if (vfsSaveTarget != null) {
            VfsSupport.writeWorkbook(vfsSaveTarget, workbook, odsFormat);
            return;
        }
        if (saveFile != null) {
            try (OutputStream outputStream =
                    new BufferedOutputStream(new FileOutputStream(saveFile))) {
                if (odsFormat) {
                    OdsCodec.writeFromWorkbook(workbook, outputStream);
                } else {
                    workbook.write(outputStream);
                }
            }
        }
    }

    @Override
    public boolean isReadOnly() {
        boolean noSaveTarget = saveFile == null && vfsSaveTarget == null;
        return readOnlyFormat || noSaveTarget;
    }

    @Override
    public DatabaseMetaData getMetaData() throws SQLException {
        checkOpen();
        return new XlsDatabaseMetaData(this);
    }

    /** Returns whether pending changes must be written back to disk on close. */
    public Boolean getWriteRequired() {
        return writeRequired;
    }

    /** Sets whether pending changes must be written back to disk on close. */
    public void setWriteRequired(Boolean writeRequired) {
        this.writeRequired = writeRequired;
    }
}
