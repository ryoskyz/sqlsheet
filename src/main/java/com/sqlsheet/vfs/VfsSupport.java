/*
 * Copyright 2026 sqlsheet contributors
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
package com.sqlsheet.vfs;

import com.sqlsheet.ods.OdsCodec;
import java.io.BufferedOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.util.Locale;
import java.util.logging.Level;
import java.util.logging.Logger;
import java.util.regex.Pattern;
import org.apache.commons.vfs2.FileObject;
import org.apache.commons.vfs2.FileSystemException;
import org.apache.commons.vfs2.VFS;
import org.apache.poi.ss.usermodel.Workbook;

/**
 * Helper utilities for resolving, reading, writing, and safely closing Apache Commons VFS 2
 * ({@code vfs:}) spreadsheet resources.
 *
 * <p>
 * VFS2 support is strictly opt-in via the explicit {@code vfs:} prefix inside a SQLSheet JDBC URL
 * (for example {@code jdbc:xls:vfs:ram:///book.xlsx} or
 * {@code jdbc:ods:vfs:zip:file:///archive.zip!/book.ods}). Bare remote URLs without {@code vfs:}
 * remain rejected by {@code XlsDriver} to preserve SSRF protection by default.
 */
public final class VfsSupport {

    /** Prefix identifying an explicit Apache Commons VFS 2 URI inside a JDBC URL. */
    public static final String VFS_PREFIX = "vfs:";

    private static final Pattern CREDENTIAL_PATTERN =
            Pattern.compile("(://)([^/@\\s:]+):([^/@\\s]*)@");

    private VfsSupport() {
        // utility class
    }

    /**
     * Returns {@code true} if the given URI string starts with the {@value #VFS_PREFIX} prefix
     * (case-insensitive).
     *
     * @param uriStr workbook URI string after stripping the JDBC scheme
     * @return {@code true} when VFS2 resolution should be used
     */
    public static boolean isVfsUri(String uriStr) {
        return uriStr != null && uriStr.toLowerCase(Locale.ROOT).startsWith(VFS_PREFIX);
    }

    /**
     * Strips the leading {@value #VFS_PREFIX} prefix from a VFS URI string.
     *
     * @param uriStr URI string starting with {@value #VFS_PREFIX}
     * @return underlying Commons VFS 2 URI string
     */
    public static String stripVfsPrefix(String uriStr) {
        if (!isVfsUri(uriStr)) {
            throw new IllegalArgumentException("Expected a " + VFS_PREFIX + " URI");
        }
        return uriStr.substring(VFS_PREFIX.length());
    }

    /**
     * Masks embedded {@code user:password@} credentials in a URI string for safe logging and error
     * messages.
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
     * Resolves an Apache Commons VFS 2 {@link FileObject} for the given raw VFS URI string (without
     * the leading {@value #VFS_PREFIX} prefix).
     *
     * @param rawVfsUri Commons VFS 2 URI (e.g. {@code ram:///book.xlsx})
     * @return resolved {@link FileObject}
     * @throws IOException if the URI is invalid or resolution fails
     */
    public static FileObject resolve(String rawVfsUri) throws IOException {
        if (rawVfsUri == null || rawVfsUri.isBlank()) {
            throw new IOException("VFS URI must not be blank");
        }
        if (rawVfsUri.indexOf('\0') >= 0) {
            throw new IOException("Unsafe null byte in VFS URI");
        }
        if (rawVfsUri.indexOf(':') <= 0) {
            throw new IOException(
                    "VFS URI must include a scheme: " + redactUri(rawVfsUri));
        }
        try {
            return VFS.getManager().resolveFile(rawVfsUri);
        } catch (FileSystemException e) {
            throw new IOException(
                    "Failed to resolve VFS resource: " + redactUri(rawVfsUri), e);
        }
    }

    /**
     * Returns {@code true} if the given {@link FileObject} supports writing (including creating a
     * new file when it does not yet exist).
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
     * Writes a POI {@link Workbook} to the given VFS2 {@link FileObject}, encoding as ODF when
     * {@code odsFormat} is {@code true}.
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

    /**
     * Closes the given {@link FileObject} without throwing, logging any error at
     * {@link Level#FINE}.
     *
     * @param fileObject VFS file to close (may be {@code null})
     * @param logger logger for diagnostics (may be {@code null})
     */
    public static void closeQuietly(FileObject fileObject, Logger logger) {
        if (fileObject == null) {
            return;
        }
        try {
            fileObject.close();
        } catch (FileSystemException e) {
            if (logger != null) {
                logger.log(
                        Level.FINE,
                        "Failed to close VFS resource: " + redactUri(fileObject.getName().getURI()),
                        e);
            }
        }
    }
}
