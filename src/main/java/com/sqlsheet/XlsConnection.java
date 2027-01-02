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
import com.sqlsheet.ods.OdsStreamingWriter;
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
import java.sql.Savepoint;
import java.sql.Statement;
import java.util.ArrayList;
import java.util.List;
import java.util.Properties;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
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

    private static final Logger LOGGER = LoggerFactory.getLogger(XlsConnection.class);
    private final Properties info;
    private final boolean odsFormat;
    private final boolean readOnlyFormat;
    private final OdsStreamingWriter odsStreamingWriter;
    private final FileObject vfsSaveTarget;
    private final List<WeakReference<XlsStatement>> activeStatements = new ArrayList<>();
    /** Open POI workbook instance backing this connection. */
    protected Workbook workbook;
    /** Target file for persisting changes, or {@code null} for read-only connections. */
    protected File saveFile;
    private boolean writeRequired;
    private boolean userReadOnly;
    private boolean autoCommit = true;
    private byte[] committedSnapshot;
    private int nextSavepointId = 1;
    private final List<SavepointEntry> savepoints = new ArrayList<>();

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

    /** Creates a streaming-write {@code .ods} connection backed by an {@link OdsStreamingWriter}. */
    XlsConnection(OdsStreamingWriter odsStreamingWriter, FileObject vfsSaveTarget, Properties info) {
        this.workbook = null;
        this.saveFile = null;
        this.vfsSaveTarget = vfsSaveTarget;
        this.odsFormat = true;
        this.readOnlyFormat = false;
        this.odsStreamingWriter = odsStreamingWriter;
        this.info = new Properties();
        if (info != null) {
            this.info.putAll(info);
        }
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
        this.odsStreamingWriter = null;
        this.info = new Properties();
        if (info != null) {
            this.info.putAll(info);
        }
    }

    /** Returns the streaming {@code .ods} writer, or {@code null} for regular connections. */
    OdsStreamingWriter getOdsStreamingWriter() {
        return odsStreamingWriter;
    }

    /** Ensures this connection allows write/DDL statements. */
    void requireWritable() throws SQLException {
        if (isReadOnly()) {
            throw new SQLException("Connection is read-only.", XlsDriver.SQLSTATE_READ_ONLY);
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
            if (isReadOnly()) {
                throw new SQLException(
                        "Cannot disable autoCommit on a read-only connection.",
                        XlsDriver.SQLSTATE_READ_ONLY);
            }
            if (odsStreamingWriter != null || workbook instanceof SXSSFWorkbook) {
                throw new SQLException(
                        "Transactions cannot be used in writeStreaming mode.",
                        XlsDriver.SQLSTATE_INVALID_PARAMETER);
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
            savepoints.clear();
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
            savepoints.clear();
            return;
        }
        try {
            byte[] bytes = serializeWorkbook(workbook);
            if (workbook.getNumberOfSheets() == 0) {
                deleteTargetIfExists();
            } else {
                writeBytesToTarget(bytes);
            }
            committedSnapshot = bytes;
            writeRequired = false;
            savepoints.clear();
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
        savepoints.clear();
        if (!writeRequired) {
            return;
        }
        restoreWorkbookFromSnapshot(committedSnapshot, false);
    }

    @Override
    public Savepoint setSavepoint() throws SQLException {
        ensureManualTransaction();
        return pushSavepoint(new SqlSheetSavepoint(nextSavepointId++, null));
    }

    @Override
    public Savepoint setSavepoint(String name) throws SQLException {
        ensureManualTransaction();
        if (name == null || name.isBlank()) {
            throw new SQLException("Savepoint name must not be null or blank.");
        }
        return pushSavepoint(new SqlSheetSavepoint(0, name));
    }

    @Override
    public void rollback(Savepoint savepoint) throws SQLException {
        int idx = findSavepointIndex(savepoint);
        SavepointEntry entry = savepoints.get(idx);
        restoreWorkbookFromSnapshot(entry.snapshot, entry.writeRequired);
        if (idx + 1 < savepoints.size()) {
            savepoints.subList(idx + 1, savepoints.size()).clear();
        }
    }

    @Override
    public void releaseSavepoint(Savepoint savepoint) throws SQLException {
        int idx = findSavepointIndex(savepoint);
        savepoints.subList(idx, savepoints.size()).clear();
    }

    private void ensureManualTransaction() throws SQLException {
        checkOpen();
        if (autoCommit) {
            throw new SQLException("Savepoints require autoCommit=false.");
        }
    }

    private Savepoint pushSavepoint(SqlSheetSavepoint sp) throws SQLException {
        try {
            byte[] snap = serializeWorkbook(workbook);
            savepoints.add(new SavepointEntry(sp, snap, writeRequired));
            return sp;
        } catch (IOException e) {
            throw new SQLException("Error while creating savepoint snapshot.", e);
        }
    }

    private int findSavepointIndex(Savepoint savepoint) throws SQLException {
        ensureManualTransaction();
        if (savepoint == null) {
            throw new SQLException("Savepoint must not be null.");
        }
        for (int i = 0; i < savepoints.size(); i++) {
            if (savepoints.get(i).savepoint == savepoint) {
                return i;
            }
        }
        throw new SQLException("Unknown or already released savepoint.");
    }

    private void restoreWorkbookFromSnapshot(byte[] snapshot, boolean targetWriteRequired)
            throws SQLException {
        Workbook restored;
        try {
            restored = deserializeWorkbook(snapshot);
        } catch (IOException e) {
            throw new SQLException("Error while rolling back transaction.", e);
        }
        resetActiveStatementCaches();
        Workbook previous = this.workbook;
        this.workbook = restored;
        this.writeRequired = targetWriteRequired;
        try {
            previous.close();
        } catch (IOException ignore) {
            LOGGER.debug("Failed to close previous workbook after rollback: {}", ignore.getMessage());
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
            VfsSupport.writeBytesAtomically(vfsSaveTarget, bytes);
            return;
        }
        if (saveFile != null) {
            VfsSupport.writeBytesAtomically(saveFile.toPath(), bytes);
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
            savepoints.clear();
            activeStatements.clear();
            try {
                if (workbook != null) {
                    workbook.close();
                }
                if (odsStreamingWriter != null) {
                    odsStreamingWriter.close();
                }
            } catch (IOException ignore) {
                LOGGER.debug("Failed to close workbook: {}", ignore.getMessage());
            } finally {
                VfsSupport.closeQuietly(vfsSaveTarget, LOGGER);
            }
        }
    }

    private void persistWorkbook() throws IOException {
        if (odsStreamingWriter != null) {
            if (odsStreamingWriter.getActiveColumnCount() < 0) {
                deleteTargetIfExists();
                return;
            }
            VfsSupport.ensureParentFolder(vfsSaveTarget);
            try (OutputStream out =
                    new BufferedOutputStream(vfsSaveTarget.getContent().getOutputStream())) {
                odsStreamingWriter.writeTo(out);
                out.flush();
            }
            return;
        }
        if (workbook.getNumberOfSheets() == 0) {
            deleteTargetIfExists();
            return;
        }
        if (vfsSaveTarget != null) {
            VfsSupport.writeWorkbook(vfsSaveTarget, workbook, odsFormat);
            return;
        }
        if (saveFile != null) {
            java.nio.file.Path parent = saveFile.toPath().toAbsolutePath().normalize().getParent();
            if (parent != null) {
                java.nio.file.Files.createDirectories(parent);
            }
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

    private void deleteTargetIfExists() throws IOException {
        if (vfsSaveTarget != null) {
            VfsSupport.deleteIfExists(vfsSaveTarget);
            return;
        }
        if (saveFile != null) {
            java.nio.file.Files.deleteIfExists(saveFile.toPath().toAbsolutePath().normalize());
        }
    }

    private boolean isInherentlyReadOnly() {
        boolean noSaveTarget = saveFile == null && vfsSaveTarget == null;
        return readOnlyFormat || noSaveTarget;
    }

    @Override
    public void setReadOnly(boolean readOnly) throws SQLException {
        checkOpen();
        if (!readOnly && isInherentlyReadOnly()) {
            throw new SQLException("Cannot disable read-only mode on a read-only connection.");
        }
        if (readOnly && !autoCommit && writeRequired) {
            throw new SQLException("Cannot enable read-only mode with uncommitted changes.");
        }
        this.userReadOnly = readOnly;
    }

    @Override
    public boolean isReadOnly() {
        return userReadOnly || isInherentlyReadOnly();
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

    private static final class SavepointEntry {
        private final SqlSheetSavepoint savepoint;
        private final byte[] snapshot;
        private final boolean writeRequired;

        private SavepointEntry(
                SqlSheetSavepoint savepoint, byte[] snapshot, boolean writeRequired) {
            this.savepoint = savepoint;
            this.snapshot = snapshot;
            this.writeRequired = writeRequired;
        }
    }

    private static final class SqlSheetSavepoint implements Savepoint {
        private final int id;
        private final String name;

        private SqlSheetSavepoint(int id, String name) {
            this.id = id;
            this.name = name;
        }

        @Override
        public int getSavepointId() throws SQLException {
            if (name != null) {
                throw new SQLException("Named savepoint does not have an ID.");
            }
            return id;
        }

        @Override
        public String getSavepointName() throws SQLException {
            if (name == null) {
                throw new SQLException("Unnamed savepoint does not have a name.");
            }
            return name;
        }
    }
}
