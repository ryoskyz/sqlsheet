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
import com.sqlsheet.stream.XlsStreamConnection;
import com.sqlsheet.util.SafePath;
import com.sqlsheet.vfs.VfsSupport;
import com.sqlsheet.xlsb.XlsbCodec;
import org.apache.commons.vfs2.FileObject;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.net.URI;
import java.net.URISyntaxException;
import java.net.URL;
import java.net.URLDecoder;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.DriverPropertyInfo;
import java.sql.SQLException;
import java.sql.SQLFeatureNotSupportedException;
import java.util.Locale;
import java.util.Properties;
import java.util.logging.Level;
import java.util.logging.Logger;
import java.util.regex.Matcher;

/**
 * SqlSheet implementation of {@link java.sql.Driver} supporting Excel ({@code .xls}/{@code .xlsx}) and LibreOffice Calc
 * ({@code .ods}) files.
 *
 * @author <a href="http://www.pcal.net">pcal</a>
 * @author <a href="http://code.google.com/p/sqlsheet">sqlsheet</a>
 */
public class XlsDriver implements java.sql.Driver {

    /** Connection property enabling streaming reads for large workbooks. */
    public static final String READ_STREAMING = "readStreaming";
    /** Connection property enabling streaming writes for large workbooks. */
    public static final String WRITE_STREAMING = "writeStreaming";
    /** Connection property specifying the 1-based header row index. */
    public static final String HEADLINE = "headLine";
    /** Connection property specifying the 0-based first data column index. */
    public static final String FIRST_COL = "firstColumn";
    /** JDBC URL scheme prefix handled by this driver. */
    public static final String URL_SCHEME = "jdbc:xls:";
    /** JDBC URL scheme prefix for LibreOffice Calc OpenDocument ({@code .ods}) files. */
    public static final String ODS_URL_SCHEME = "jdbc:ods:";
    /** File extension for macro-enabled Excel workbooks (read-only). */
    public static final String XLSM_EXTENSION = ".xlsm";
    /** Full driver version loaded from JAR manifest or generated version properties. */
    public static final String DRIVER_VERSION = loadDriverVersion(
            XlsDriver.class.getPackage().getImplementationVersion(),
            "META-INF/sqlsheet-version.properties");
    /** Major driver version parsed from {@link #DRIVER_VERSION}. */
    public static final int DRIVER_MAJOR_VERSION = parseVersionPart(DRIVER_VERSION, 0);
    /** Minor driver version parsed from {@link #DRIVER_VERSION}. */
    public static final int DRIVER_MINOR_VERSION = parseVersionPart(DRIVER_VERSION, 1);
    /** Standard message thrown for unimplemented or unsupported JDBC features. */
    public static final String NOT_SUPPORTED_MESSAGE = "Not supported yet.";
    /** Shared logger for driver diagnostics. */
    public static final Logger LOGGER = Logger.getLogger(XlsDriver.class.getName());

    static {
        try {
            DriverManager.registerDriver(new XlsDriver());
        } catch (SQLException e) {
            LOGGER.log(Level.SEVERE, "Couldn't register " + XlsDriver.class.getName(), e);
        }
    }

    /**
     * Resolves the driver version from the manifest implementation version, falling back to the generated resource file
     * and finally {@code "0.0.0"}.
     */
    static String loadDriverVersion(String implVersion, String resourcePath) {
        if (implVersion != null && !implVersion.isBlank()) {
            return implVersion.trim();
        }
        try (InputStream in = XlsDriver.class.getClassLoader().getResourceAsStream(resourcePath)) {
            if (in != null) {
                Properties props = new Properties();
                props.load(in);
                String version = props.getProperty("version");
                if (version != null && !version.isBlank()) {
                    return version.trim();
                }
            }
        } catch (IOException e) {
            LOGGER.log(Level.FINE, "Could not read " + resourcePath, e);
        }
        return "0.0.0";
    }

    /** Parses the numeric segment at {@code partIndex} from a dot-separated version string. */
    static int parseVersionPart(String version, int partIndex) {
        int start = 0;
        for (int current = 0; current <= partIndex; current++) {
            int dot = version.indexOf('.', start);
            int end = dot < 0 ? version.length() : dot;
            if (current == partIndex) {
                String token = version.substring(start, end);
                int dash = token.indexOf('-');
                String numeric = dash < 0 ? token : token.substring(0, dash);
                try {
                    return Integer.parseInt(numeric);
                } catch (NumberFormatException e) {
                    return 0;
                }
            }
            if (dot < 0) {
                return 0;
            }
            start = dot + 1;
        }
        return 0;
    }

    /**
     * Checks whether the given filename, path, or URI string has a {@code .xlsm} extension (case-insensitive).
     *
     * @param name filename, path, or URI string
     * @return {@code true} if it ends with {@code .xlsm}
     */
    public static boolean isXlsmFileName(String name) {
        return name != null && name.toLowerCase(Locale.ROOT).endsWith(XLSM_EXTENSION);
    }

    /**
     * Returns the current user's home directory.
     *
     * @return the actual $HOME folder of the user
     */
    public static File getHomeFolder() {
        return new File(System.getProperty("user.home"));
    }

    /**
     * Expands {@code ~} and {@code ${user.home}} placeholders in a URI string.
     *
     * @param uriStr the String representation of an URI containing "~" or "${user.home}"
     * @return the expanded URI (resolving "~" and "${user.home}" to the actual $HOME folder)
     */
    public static String resolveHomeUriStr(String uriStr) {
        String homePathStr = getHomeFolder().toURI().getPath();

        String expandedURIStr = uriStr.replaceFirst("~", Matcher.quoteReplacement(homePathStr));
        expandedURIStr =
                expandedURIStr.replaceFirst("\\$\\{user.home}",
                        Matcher.quoteReplacement(homePathStr));

        return expandedURIStr;
    }

    /**
     * Opens an {@link InputStream} only for explicitly allowed local URL protocols ({@code file:} or {@code jar:}
     * pointing to a local {@code file:}), preventing SSRF via remote URLs.
     *
     * @param url target URL
     * @return opened {@link InputStream}
     * @throws IOException if the URL protocol is disallowed or opening fails
     */
    public static InputStream openAllowedStream(URL url) throws IOException {
        if (url == null) {
            throw new IOException("Workbook URL must not be null");
        }
        String protocol = url.getProtocol() == null
                ? ""
                : url.getProtocol().toLowerCase(Locale.ROOT);
        if ("file".equals(protocol)) {
            File file = toSafeFile(url);
            return new FileInputStream(file);
        }
        if ("jar".equals(protocol)) {
            String path = url.getPath();
            if (path == null || !path.toLowerCase(Locale.ROOT).startsWith("file:")) {
                throw new IOException("Disallowed JAR resource protocol in URL: " + protocol);
            }
            return url.openStream();
        }
        throw new IOException("Disallowed URL protocol: " + protocol);
    }

    /**
     * Converts a {@code file:} URL into a normalized {@link File} after checking for null bytes.
     *
     * @param url file URL
     * @return normalized {@link File}
     * @throws IOException if conversion fails or path is unsafe
     */
    public static File toSafeFile(URL url) throws IOException {
        if (url == null || !"file".equalsIgnoreCase(url.getProtocol())) {
            throw new IOException("Expected a file: URL");
        }
        try {
            URI uri = url.toURI();
            Path path = Paths.get(uri).toAbsolutePath().normalize();
            String pathStr = path.toString();
            if (pathStr.indexOf('\0') >= 0) {
                throw new IOException("Unsafe null byte in file path");
            }
            return path.toFile();
        } catch (URISyntaxException | IllegalArgumentException e) {
            throw new IOException("Invalid file URL: " + url, e);
        }
    }

    private static void validateClasspathResourcePath(String resourcePath) throws SQLException {
        if (resourcePath == null || resourcePath.isEmpty() || resourcePath.indexOf('\0') >= 0) {
            throw new SQLException("Invalid classpath resource path: " + resourcePath);
        }
        String normalized = resourcePath.replace('\\', '/');
        if (!normalized.startsWith("/")) {
            throw new SQLException("Classpath resource path must start with '/': " + resourcePath);
        }
        if (SafePath.containsParentSegment(normalized)) {
            throw new SQLException(
                    "Path traversal is not allowed in classpath resource path: " + resourcePath);
        }
    }

    @Override
    public DriverPropertyInfo[] getPropertyInfo(String url, Properties info) {
        return new DriverPropertyInfo[0];
    }

    /**
     * Attempts to make a database connection to the given URL.
     *
     * <p>
     * Valid URL scheme is {@code jdbc:xls:} (for {@code .xls} and {@code .xlsx}).
     *
     * <p>
     * Valid samples are:
     * <ul>
     * <li>jdbc:xls:file://${user.home}/dataSource.xlsx
     * <li>jdbc:xls:file://~/dataSource.xlsx
     * <li>jdbc:xls:classpath:/com/sqlsheet/dataSource.xlsx
     * <li>jdbc:xls:ram:///dataSource.xlsx
     * <li>jdbc:ods:zip:file:///archive.zip!/dataSource.ods
     * </ul>
     *
     * @param url the URL of the database to which to connect
     * @param info arbitrary string tag/value pairs as connection arguments (may be {@code null})
     * @return a {@link Connection} object representing the connection, or {@code null} if the URL is not accepted by
     *         this driver
     * @throws SQLException if a database access error occurs
     */
    @Override
    @SuppressWarnings("PMD.NPathComplexity")
    public Connection connect(String url, Properties info) throws SQLException {
        if (url == null) {
            throw new IllegalArgumentException("Null url");
        }
        if (!acceptsURL(url)) {
            return null;
        }
        String trimmedUrl = url.trim();

        Properties props = new Properties();
        if (info != null) {
            props.putAll(info);
        }

        int questionIndex = trimmedUrl.indexOf('?');
        if (questionIndex >= 0) {
            parseQueryProperties(trimmedUrl.substring(questionIndex + 1), props);
        }
        String strippedUrlStr = questionIndex >= 0
                ? trimmedUrl.substring(0, questionIndex)
                : trimmedUrl;

        try {
            String lowerTrimmed = strippedUrlStr.toLowerCase(Locale.ROOT);
            boolean isOdsScheme = lowerTrimmed.startsWith(ODS_URL_SCHEME);
            int schemeLength = isOdsScheme ? ODS_URL_SCHEME.length() : URL_SCHEME.length();
            String workbookUriStr = strippedUrlStr.substring(schemeLength);
            workbookUriStr = resolveHomeUriStr(workbookUriStr);
            if (workbookUriStr.indexOf('\0') >= 0) {
                throw new SQLException("Invalid null byte in URL");
            }
            boolean isOds = isOdsScheme || OdsCodec.isOdsFileName(workbookUriStr);
            boolean isXlsb = !isOds && XlsbCodec.isXlsbFileName(workbookUriStr);
            boolean isXlsm = !isOds && !isXlsb && isXlsmFileName(workbookUriStr);
            boolean isReadOnlyFmt = isXlsm || isXlsb;
            String lowerUri = workbookUriStr.toLowerCase(Locale.ROOT);
            boolean isClasspath = lowerUri.startsWith("classpath:");
            boolean isLocalFile = lowerUri.startsWith("file:");
            if (!isClasspath && !isLocalFile) {
                return connectVfs(workbookUriStr, isOds, isXlsm, isXlsb, props);
            }
            URL workbookUrl = resolveWorkbookUrl(workbookUriStr);

            if (has(props, READ_STREAMING)) {
                if (isOds || isXlsb) {
                    throw notSupported();
                }
                return new XlsStreamConnection(workbookUrl, props);
            }

            if (isReadOnlyFmt && has(props, WRITE_STREAMING)) {
                throw notSupported();
            }

            if (!isClasspath && "file".equalsIgnoreCase(workbookUrl.getProtocol())) {
                File file = toSafeFile(workbookUrl);
                if (isReadOnlyFmt) {
                    ensureReadOnlyWorkbookExists(file.exists() && file.length() > 0, isXlsb, file.getName());
                    try (InputStream in = new FileInputStream(file)) {
                        return new XlsConnection(
                                readWorkbook(in, false, isXlsb, false), null, null, props, false, true);
                    }
                }
                if (isOds) {
                    return new XlsConnection(getOrCreateOdsWorkbook(file), file, props, true);
                }
                if (has(props, WRITE_STREAMING)) {
                    return new XlsConnection(getOrCreateXlsxStream(file), file, props);
                }
                return new XlsConnection(getOrCreateWorkbook(file), file, props);
            }

            try (InputStream in = openAllowedStream(workbookUrl)) {
                Workbook workbook = readWorkbook(in, isOds, isXlsb, false);
                return new XlsConnection(workbook, null, null, props, isOds, isReadOnlyFmt);
            }
        } catch (SQLException e) {
            throw e;
        } catch (Exception e) {
            throw new SQLException(e.getMessage(), e);
        }
    }

    private void ensureReadOnlyWorkbookExists(boolean existsWithContent, boolean isXlsb, String label)
            throws SQLException {
        if (!existsWithContent) {
            String ext = isXlsb ? XlsbCodec.XLSB_EXTENSION : XLSM_EXTENSION;
            throw new SQLException("Cannot create new " + ext + " workbook (read-only format): " + label);
        }
    }

    private Connection connectVfs(
            String rawVfsUri, boolean isOds, boolean isXlsm, boolean isXlsb, Properties props)
            throws IOException, SQLException {
        boolean isReadOnlyFmt = isXlsm || isXlsb;
        boolean allowRemote = has(props, VfsSupport.ALLOW_REMOTE_PROPERTY);
        FileObject fileObject = VfsSupport.resolve(rawVfsUri, allowRemote);
        boolean transferOwnership = false;
        try {
            if (has(props, READ_STREAMING)) {
                if (isOds || isXlsb) {
                    throw notSupported();
                }
                try (InputStream in = fileObject.getContent().getInputStream()) {
                    return new XlsStreamConnection(in, props);
                }
            }
            if (isReadOnlyFmt) {
                if (has(props, WRITE_STREAMING)) {
                    throw notSupported();
                }
                ensureReadOnlyWorkbookExists(
                        fileObject.exists() && fileObject.getContent().getSize() > 0,
                        isXlsb,
                        VfsSupport.redactUri(rawVfsUri));
                try (InputStream in = fileObject.getContent().getInputStream()) {
                    return new XlsConnection(
                            readWorkbook(in, false, isXlsb, false), null, null, props, false, true);
                }
            }
            boolean writeStreaming = has(props, WRITE_STREAMING);
            if (VfsSupport.isWritable(fileObject)) {
                ensureVfsWorkbookExists(fileObject, rawVfsUri, isOds, writeStreaming);
                Workbook workbook;
                try (InputStream in = fileObject.getContent().getInputStream()) {
                    workbook = readWorkbook(in, isOds, false, writeStreaming);
                }
                transferOwnership = true;
                return new XlsConnection(workbook, fileObject, props, isOds);
            }
            try (InputStream in = fileObject.getContent().getInputStream()) {
                Workbook workbook = readWorkbook(in, isOds, false, false);
                return new XlsConnection(workbook, (File) null, props, isOds);
            }
        } finally {
            if (!transferOwnership) {
                VfsSupport.closeQuietly(fileObject, LOGGER);
            }
        }
    }

    private void ensureVfsWorkbookExists(
            FileObject fileObject, String rawVfsUri, boolean isOds, boolean writeStreaming)
            throws IOException {
        if (fileObject.exists() && fileObject.getContent().getSize() != 0) {
            if (writeStreaming && !isOds) {
                LOGGER.warning(
                        "File " + VfsSupport.redactUri(rawVfsUri)
                                + " is not empty, and will parsed to memory!");
            }
            return;
        }
        try (Workbook empty = createEmptyWorkbook(isOds, writeStreaming, rawVfsUri)) {
            VfsSupport.writeWorkbook(fileObject, empty, isOds);
        }
    }

    private Workbook createEmptyWorkbook(boolean isOds, boolean writeStreaming, String name) {
        if (isOds) {
            return OdsCodec.createEmptyWorkbook();
        }
        if (writeStreaming || name.toLowerCase(Locale.ROOT).endsWith("x")) {
            return new XSSFWorkbook();
        }
        return new HSSFWorkbook();
    }

    private Workbook readWorkbook(
            InputStream in, boolean isOds, boolean isXlsb, boolean writeStreaming)
            throws IOException {
        if (isOds) {
            return OdsCodec.readToWorkbook(in);
        }
        if (isXlsb) {
            return XlsbCodec.readToWorkbook(in);
        }
        if (writeStreaming) {
            return new SXSSFWorkbook(new XSSFWorkbook(in), 1000, false);
        }
        return WorkbookFactory.create(in);
    }

    private void parseQueryProperties(String query, Properties props) throws SQLException {
        if (query.isEmpty()) {
            return;
        }
        int start = 0;
        while (start < query.length()) {
            int amp = query.indexOf('&', start);
            String pair = amp < 0 ? query.substring(start) : query.substring(start, amp);
            start = amp < 0 ? query.length() : amp + 1;
            if (pair.isEmpty()) {
                continue;
            }
            int eqIndex = pair.indexOf('=');
            if (eqIndex < 0) {
                String key = URLDecoder.decode(pair, StandardCharsets.UTF_8);
                props.setProperty(key, Boolean.TRUE.toString());
            } else if (eqIndex == 0) {
                throw new SQLException("Invalid property: " + pair);
            } else {
                String key = URLDecoder.decode(pair.substring(0, eqIndex), StandardCharsets.UTF_8);
                String value =
                        URLDecoder.decode(pair.substring(eqIndex + 1), StandardCharsets.UTF_8);
                props.setProperty(key, value);
            }
        }
    }

    private URL resolveWorkbookUrl(String workbookUriStr) throws SQLException, IOException {
        URI workbookUri;
        try {
            workbookUri = new URI(workbookUriStr);
        } catch (URISyntaxException ex) {
            // Handle raw Windows file paths like file:C:\path\file.xlsx
            if (workbookUriStr.toLowerCase(Locale.ROOT).startsWith("file:")) {
                String rawPath = workbookUriStr.substring("file:".length());
                Path normalized = Paths.get(rawPath).toAbsolutePath().normalize();
                return normalized.toUri().toURL();
            }
            throw new SQLException("Invalid workbook URI: " + workbookUriStr, ex);
        }

        String lowerScheme = workbookUri.getScheme().toLowerCase(Locale.ROOT);
        if ("file".equals(lowerScheme)) {
            if (workbookUri.isOpaque()) {
                String rawPath = workbookUri.getSchemeSpecificPart();
                Path normalized = Paths.get(rawPath).toAbsolutePath().normalize();
                return normalized.toUri().toURL();
            }
            return workbookUri.toURL();
        }
        String path = workbookUri.getPath();
        validateClasspathResourcePath(path);
        URL resource = XlsDriver.class.getResource(path);
        if (resource == null) {
            throw new SQLException("Classpath resource not found: " + path);
        }
        return resource;
    }

    /** Returns {@code true} if the named property is present and equals {@code true}. */
    boolean has(Properties info, String key) {
        if (info == null) {
            return false;
        }
        Object value = info.get(key);
        return value != null && Boolean.TRUE.toString().equalsIgnoreCase(value.toString());
    }

    private SXSSFWorkbook getOrCreateXlsxStream(File source) throws IOException {
        if (source.exists() && source.length() != 0) {
            LOGGER.warning(
                    "File " + source.getPath() + " is not empty, and will parsed to memory!");
        } else {
            try (Workbook workbook = new XSSFWorkbook()) {
                flushWorkbook(workbook, source);
            }
        }
        try (InputStream in = new FileInputStream(source)) {
            return new SXSSFWorkbook(new XSSFWorkbook(in), 1000, false);
        }
    }

    private Workbook getOrCreateOdsWorkbook(File file) throws IOException {
        if (!file.exists() || file.length() == 0) {
            try (Workbook workbook = OdsCodec.createEmptyWorkbook();
                    FileOutputStream fileOut = new FileOutputStream(file)) {
                OdsCodec.writeFromWorkbook(workbook, fileOut);
                fileOut.flush();
            }
        }
        try (InputStream in = new FileInputStream(file)) {
            return OdsCodec.readToWorkbook(in);
        }
    }

    private Workbook getOrCreateWorkbook(File file) throws IOException {
        if (!file.exists() || file.length() == 0) {
            try (Workbook workbook = file.getPath().toLowerCase(Locale.ROOT).endsWith("x")
                    ? new XSSFWorkbook()
                    : new HSSFWorkbook()) {
                flushWorkbook(workbook, file);
            }
        }
        try (InputStream in = new FileInputStream(file)) {
            return WorkbookFactory.create(in);
        }
    }

    private void flushWorkbook(Workbook workbook, File file) throws IOException {
        try (FileOutputStream fileOut = new FileOutputStream(file)) {
            workbook.write(fileOut);
            fileOut.flush();
        }
    }

    @Override
    public boolean acceptsURL(String url) {
        if (url == null) {
            return false;
        }
        String lower = url.trim().toLowerCase(Locale.ROOT);
        return lower.startsWith(URL_SCHEME) || lower.startsWith(ODS_URL_SCHEME);
    }

    @Override
    public boolean jdbcCompliant() { // LOLZ!
        return true;
    }

    @Override
    public int getMajorVersion() {
        return DRIVER_MAJOR_VERSION;
    }

    @Override
    public int getMinorVersion() {
        return DRIVER_MINOR_VERSION;
    }

    /** Creates a {@link SQLFeatureNotSupportedException} with {@link #NOT_SUPPORTED_MESSAGE}. */
    public static SQLFeatureNotSupportedException notSupported() {
        return new SQLFeatureNotSupportedException(NOT_SUPPORTED_MESSAGE);
    }

    @Override
    public Logger getParentLogger() throws SQLFeatureNotSupportedException {
        throw notSupported();
    }
}
