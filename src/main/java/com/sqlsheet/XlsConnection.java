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
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.lang.ref.WeakReference;
import java.sql.Connection;
import java.sql.DatabaseMetaData;
import java.sql.PreparedStatement;
import java.sql.SQLException;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.Properties;
import java.util.logging.Logger;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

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
    private final List<WeakReference<XlsStatement>> activeStatements = new ArrayList<>();
    /** Open POI workbook instance backing this connection. */
    protected Workbook workbook;
    /** Target file for persisting changes, or {@code null} for read-only connections. */
    protected File saveFile;
    private boolean writeRequired;
    private boolean autoCommit = true;
    private byte[] committedSnapshot;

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
        XlsStatement stmt = new XlsStatement(this);
        registerStatement(stmt);
        return stmt;
    }

    @Override
    public PreparedStatement prepareStatement(String sql) throws SQLException {
        checkOpen();
        XlsPreparedStatement stmt = new XlsPreparedStatement(this, sql);
        registerStatement(stmt);
        return stmt;
    }

    private void registerStatement(XlsStatement stmt) {
        activeStatements.removeIf(ref -> ref.get() == null);
        activeStatements.add(new WeakReference<>(stmt));
    }

    private void resetActiveStatementCaches() {
        activeStatements.removeIf(ref -> {
            XlsStatement stmt = ref.get();
            if (stmt == null) {
                return true;
            }
            stmt.invalidateCachedResultSets();
            return false;
        });
    }

    @Override
    public boolean getAutoCommit() {
        return autoCommit;
    }

    @Override
    public void setAutoCommit(boolean autoCommit) throws SQLException {
        checkOpen();
        if (this.autoCommit == autoCommit) {
            return;
        }
        if (!autoCommit) {
            if (isReadOnly() || workbook instanceof SXSSFWorkbook) {
                throw XlsDriver.notSupported();
            }
            try {
                committedSnapshot = serializeWorkbook(workbook);
            } catch (IOException e) {
                throw new SQLException("Error while creating transaction snapshot.", e);
            }
            this.autoCommit = false;
        } else {
            if (writeRequired) {
                commit();
            }
            committedSnapshot = null;
            this.autoCommit = true;
        }
    }

    @Override
    public void commit() throws SQLException {
        checkOpen();
        if (autoCommit) {
            throw new SQLException("Cannot commit when autoCommit is enabled.");
        }
        if (!writeRequired) {
            return;
        }
        try {
            byte[] bytes = serializeWorkbook(workbook);
            writeBytesToTarget(bytes);
            committedSnapshot = bytes;
            writeRequired = false;
        } catch (IOException e) {
            throw new SQLException("Error while committing transaction.", e);
        }
    }

    @Override
    public void rollback() throws SQLException {
        checkOpen();
        if (autoCommit) {
            throw new SQLException("Cannot rollback when autoCommit is enabled.");
        }
        if (!writeRequired) {
            return;
        }
        Workbook restored;
        try {
            restored = deserializeWorkbook(committedSnapshot);
        } catch (IOException e) {
            throw new SQLException("Error while rolling back transaction.", e);
        }
        resetActiveStatementCaches();
        Workbook previous = this.workbook;
        this.workbook = restored;
        this.writeRequired = false;
        try {
            previous.close();
        } catch (IOException ignore) {
            LOGGER.fine("Failed to close previous workbook after rollback: " + ignore.getMessage());
        }
    }

    private byte[] serializeWorkbook(Workbook target) throws IOException {
        try (ByteArrayOutputStream out = new ByteArrayOutputStream()) {
            if (odsFormat) {
                OdsCodec.writeFromWorkbook(target, out);
            } else {
                target.write(out);
            }
            return out.toByteArray();
        }
    }

    private Workbook deserializeWorkbook(byte[] bytes) throws IOException {
        try (InputStream in = new ByteArrayInputStream(bytes)) {
            return odsFormat ? OdsCodec.readToWorkbook(in) : WorkbookFactory.create(in);
        }
    }

    private void writeBytesToTarget(byte[] bytes) throws IOException {
        if (vfsSaveTarget != null) {
            try (OutputStream out =
                    new BufferedOutputStream(vfsSaveTarget.getContent().getOutputStream())) {
                out.write(bytes);
                out.flush();
            }
            return;
        }
        if (saveFile != null) {
            try (OutputStream out = new BufferedOutputStream(new FileOutputStream(saveFile))) {
                out.write(bytes);
                out.flush();
            }
        }
    }

    @Override
    public void close() throws SQLException {
        if (!markClosed()) {
            return;
        }
        try {
            if (autoCommit && writeRequired) {
                persistWorkbook();
            }
        } catch (IOException exception) {
            throw new SQLException("Error while persisting changes.", exception);
        } finally {
            committedSnapshot = null;
            activeStatements.clear();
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
