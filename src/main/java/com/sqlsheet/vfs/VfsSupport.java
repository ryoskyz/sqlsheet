/*
 * Copyright 2026 sqlsheet contributors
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
package com.sqlsheet.vfs;

import com.sqlsheet.ods.OdsCodec;
import java.io.BufferedOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.ByteBuffer;
import java.nio.channels.FileChannel;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.nio.file.StandardOpenOption;
import java.util.Locale;
import java.util.Set;
import java.util.UUID;
import java.util.regex.Pattern;
import org.apache.commons.vfs2.FileObject;
import org.apache.commons.vfs2.FileSystemException;
import org.apache.commons.vfs2.VFS;
import org.apache.poi.ss.usermodel.Workbook;
import org.jspecify.annotations.Nullable;
import org.slf4j.Logger;

/**
 * Helper utilities for resolving, reading, writing, and safely closing Apache Commons VFS 2 spreadsheet resources.
 *
 * <p>
 * VFS2 URIs are supported directly without any {@code vfs:} prefix (for example {@code jdbc:xls:ram:///book.xlsx} or
 * {@code jdbc:ods:zip:file:///archive.zip!/book.ods}). Local, in-memory, and archive schemes are allowed by default;
 * remote schemes (such as {@code http}, {@code https}, {@code ftp}, {@code sftp}) require {@code allowRemote=true} to
 * preserve SSRF protection by default.
 */
public final class VfsSupport {

    /** Connection property enabling remote VFS2 schemes (e.g. {@code http}, {@code sftp}). */
    public static final String ALLOW_REMOTE_PROPERTY = "allowRemote";

    private static final Set<String> DEFAULT_ALLOWED_SCHEMES =
            Set.of("file", "ram", "tmp", "res", "zip", "jar", "tar", "tgz", "tbz2", "gz", "bz2");

    private static final Set<String> NESTED_ARCHIVE_SCHEMES =
            Set.of("zip", "jar", "tar", "tgz", "tbz2", "gz", "bz2");

    private static final Pattern CREDENTIAL_PATTERN =
            Pattern.compile("(://)([^/@\\s:]+):([^/@\\s]*)@");

    private VfsSupport() {
        // utility class
    }

    /**
     * Masks embedded {@code user:password@} credentials in a URI string for safe logging and error messages.
     *
     * @param uriStr raw URI string (may be {@code null})
     * @return redacted URI string, or {@code ""} when input is {@code null}
     */
    public static String redactUri(String uriStr) {
        if (uriStr == null) {
            return "";
        }
        return CREDENTIAL_PATTERN.matcher(uriStr).replaceAll("$1$2:***@");
    }

    /**
     * Validates that the given VFS2 URI (and any nested archive layers such as {@code zip:http:}) only uses
     * default-allowed schemes unless {@code allowRemote} is {@code true}.
     *
     * @param vfsUri raw Commons VFS 2 URI
     * @param allowRemote whether remote schemes are explicitly permitted
     * @throws IOException if the URI is invalid or uses a disallowed scheme
     */
    public static void validateScheme(String vfsUri, boolean allowRemote) throws IOException {
        if (vfsUri == null || vfsUri.isBlank()) {
            throw new IOException("VFS URI must not be blank");
        }
        if (vfsUri.indexOf('\0') >= 0) {
            throw new IOException("Unsafe null byte in VFS URI");
        }
        String current = vfsUri;
        while (true) {
            int colon = current.indexOf(':');
            if (colon <= 0) {
                throw new IOException("VFS URI must include a scheme: " + redactUri(vfsUri));
            }
            String scheme = current.substring(0, colon).toLowerCase(Locale.ROOT);
            if (!allowRemote && !DEFAULT_ALLOWED_SCHEMES.contains(scheme)) {
                throw new IOException(
                        "Remote or unsupported URI scheme '" + scheme + "' in: "
                                + redactUri(vfsUri)
                                + " (set " + ALLOW_REMOTE_PROPERTY + "=true to enable remote VFS)");
            }
            if (!NESTED_ARCHIVE_SCHEMES.contains(scheme)) {
                return;
            }
            current = current.substring(colon + 1);
            if (current.isBlank()) {
                throw new IOException(
                        "Incomplete nested VFS URI: " + redactUri(vfsUri));
            }
        }
    }

    /**
     * Resolves an Apache Commons VFS 2 {@link FileObject} for the given URI after validating its scheme against
     * {@code allowRemote}.
     *
     * @param vfsUri Commons VFS 2 URI (e.g. {@code ram:///book.xlsx})
     * @param allowRemote whether remote schemes are explicitly permitted
     * @return resolved {@link FileObject}
     * @throws IOException if the URI is invalid, disallowed, or resolution fails
     */
    public static FileObject resolve(String vfsUri, boolean allowRemote) throws IOException {
        validateScheme(vfsUri, allowRemote);
        try {
            return VFS.getManager().resolveFile(vfsUri);
        } catch (FileSystemException e) {
            throw new IOException("Failed to resolve VFS resource: " + redactUri(vfsUri), e);
        }
    }

    /**
     * Returns {@code true} if the given {@link FileObject} supports writing (including creating a new file when it does
     * not yet exist).
     *
     * @param fileObject resolved VFS file
     * @return {@code true} if writable
     * @throws IOException if capability inspection fails
     */
    public static boolean isWritable(FileObject fileObject) throws IOException {
        if (fileObject == null) {
            return false;
        }
        return fileObject.isWriteable();
    }

    /**
     * Writes a POI {@link Workbook} to the given VFS2 {@link FileObject}, encoding as ODF when {@code odsFormat} is
     * {@code true}.
     *
     * @param fileObject destination VFS file
     * @param workbook workbook to write
     * @param odsFormat {@code true} to write as OpenDocument Spreadsheet ({@code .ods})
     * @throws IOException if writing fails
     */
    public static void writeWorkbook(FileObject fileObject, Workbook workbook, boolean odsFormat)
            throws IOException {
        if (fileObject == null) {
            throw new IllegalArgumentException("fileObject must not be null");
        }
        if (workbook == null) {
            throw new IllegalArgumentException("workbook must not be null");
        }
        ensureParentFolder(fileObject);
        try (OutputStream out =
                new BufferedOutputStream(fileObject.getContent().getOutputStream())) {
            if (odsFormat) {
                OdsCodec.writeFromWorkbook(workbook, out);
            } else {
                workbook.write(out);
            }
            out.flush();
        }
    }

    /** Ensures the parent folder of {@code target} exists, creating missing directories if needed. */
    public static void ensureParentFolder(FileObject target) throws IOException {
        if (target == null) {
            return;
        }
        FileObject parent = target.getParent();
        if (parent != null && !parent.exists()) {
            parent.createFolder();
        }
        target.refresh();
    }

    /** Deletes {@code target} if it exists, throwing {@link IOException} if deletion fails. */
    public static void deleteIfExists(FileObject target) throws IOException {
        if (target == null || !target.exists()) {
            return;
        }
        if ("file".equalsIgnoreCase(target.getName().getScheme())) {
            Files.deleteIfExists(target.getPath().toAbsolutePath().normalize());
            target.refresh();
            return;
        }
        if (!target.delete()) {
            throw new IOException(
                    "Failed to delete empty workbook: " + redactUri(target.getName().getURI()));
        }
    }

    /**
     * Writes bytes atomically to a local {@link Path} using a sibling temporary file,
     * {@link FileChannel#force(boolean)}, and {@link StandardCopyOption#ATOMIC_MOVE} (falling back to
     * {@link StandardCopyOption#REPLACE_EXISTING} if atomic move is unsupported).
     *
     * @param target destination local file path
     * @param bytes full contents to write
     * @throws IOException if writing or replacing the target fails
     */
    public static void writeBytesAtomically(Path target, byte[] bytes) throws IOException {
        if (target == null) {
            throw new IllegalArgumentException("target must not be null");
        }
        if (bytes == null) {
            throw new IllegalArgumentException("bytes must not be null");
        }
        Path normalized = target.toAbsolutePath().normalize();
        Path parent = normalized.getParent();
        if (parent == null) {
            throw new IOException("Target path has no parent directory: " + normalized);
        }
        Files.createDirectories(parent);
        Path temp = Files.createTempFile(parent, ".sqlsheet-", ".tmp");
        try {
            try (FileChannel channel = FileChannel.open(
                    temp, StandardOpenOption.WRITE, StandardOpenOption.TRUNCATE_EXISTING)) {
                ByteBuffer buffer = ByteBuffer.wrap(bytes);
                while (buffer.hasRemaining()) {
                    channel.write(buffer);
                }
                channel.force(true);
            }
            try {
                Files.move(
                        temp,
                        normalized,
                        StandardCopyOption.REPLACE_EXISTING,
                        StandardCopyOption.ATOMIC_MOVE);
            } catch (AtomicMoveNotSupportedException ignored) {
                Files.move(temp, normalized, StandardCopyOption.REPLACE_EXISTING);
            }
        } finally {
            Files.deleteIfExists(temp);
        }
    }

    /**
     * Writes bytes atomically to a writable VFS2 {@link FileObject}. Local {@code file:} targets use
     * {@link #writeBytesAtomically(Path, byte[])} with {@code fsync} and atomic replace; other writable VFS2 providers
     * ({@code ram://}, {@code sftp://}, {@code ftp://}, etc.) stage the full payload into a sibling temporary file and
     * replace via {@link FileObject#moveTo}.
     *
     * @param target destination VFS2 file
     * @param bytes full contents to write
     * @throws IOException if writing or replacing the target fails
     */
    public static void writeBytesAtomically(FileObject target, byte[] bytes) throws IOException {
        if (target == null) {
            throw new IllegalArgumentException("target must not be null");
        }
        if (bytes == null) {
            throw new IllegalArgumentException("bytes must not be null");
        }
        if ("file".equalsIgnoreCase(target.getName().getScheme())) {
            writeBytesAtomically(target.getPath(), bytes);
            return;
        }
        ensureParentFolder(target);
        FileObject parent = target.getParent();
        if (parent == null) {
            writeBytesDirect(target, bytes);
            return;
        }
        FileObject temp = parent.resolveFile(".sqlsheet-" + UUID.randomUUID() + ".tmp");
        try {
            writeBytesDirect(temp, bytes);
            try {
                temp.moveTo(target);
            } catch (FileSystemException ignored) {
                // Some VFS2 providers (e.g. RamFileSystem on existing targets, or FTP/SFTP without
                // overwrite-rename) cannot moveTo over an existing file; overwrite directly after
                // staging succeeded.
                writeBytesDirect(target, bytes);
            }
        } finally {
            try {
                if (temp.exists()) {
                    temp.delete();
                }
            } catch (FileSystemException ignored) {
                // best-effort cleanup of staging file
            }
            closeQuietly(temp, null);
        }
    }

    private static void writeBytesDirect(FileObject target, byte[] bytes) throws IOException {
        try (OutputStream out = new BufferedOutputStream(target.getContent().getOutputStream())) {
            out.write(bytes);
            out.flush();
        }
    }

    /**
     * Closes the given {@link FileObject} without throwing, logging any error at {@code debug} level.
     *
     * @param fileObject VFS file to close (may be {@code null})
     * @param logger logger for diagnostics (may be {@code null})
     */
    public static void closeQuietly(@Nullable FileObject fileObject, @Nullable Logger logger) {
        if (fileObject == null) {
            return;
        }
        try {
            fileObject.close();
        } catch (FileSystemException e) {
            if (logger != null) {
                logger.debug(
                        "Failed to close VFS resource: {}",
                        redactUri(fileObject.getName().getURI()),
                        e);
            }
        }
    }
}
