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
package com.sqlsheet.ods;

import com.sqlsheet.stream.StreamingRowSource;
import com.sqlsheet.util.SafePath;
import com.sqlsheet.util.SafeXml;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.HashSet;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.CRC32;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;
import javax.xml.stream.XMLStreamWriter;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * Self-contained, XXE-hardened and zip-bomb-protected reader/writer for LibreOffice Calc OpenDocument Spreadsheet
 * ({@code .ods}) files.
 *
 * <p>
 * Converts between ODF 1.2/1.3 spreadsheet archives and Apache POI {@link Workbook} instances so SQLSheet JDBC features
 * work with LibreOffice Calc spreadsheets.
 */
public final class OdsCodec {

    /** File extension for OpenDocument Spreadsheet archives. */
    public static final String ODS_EXTENSION = ".ods";
    /** ODF media type for OpenDocument Spreadsheet archives. */
    public static final String ODS_MIME_TYPE = "application/vnd.oasis.opendocument.spreadsheet";

    /** ODF office XML namespace URI. */
    static final String NS_OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    /** ODF table XML namespace URI. */
    static final String NS_TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    /** ODF text XML namespace URI. */
    static final String NS_TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    /** ODF style XML namespace URI. */
    static final String NS_STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    /** ODF data style XML namespace URI. */
    static final String NS_NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
    /** ODF manifest XML namespace URI. */
    static final String NS_MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
    /** ODF OpenFormula namespace URI. */
    static final String NS_OF = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
    /** LibreOffice Calc extension XML namespace URI. */
    static final String NS_CALCEXT =
            "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";

    /** Maximum number of ZIP entries permitted in an ODS archive. */
    static final int MAX_ZIP_ENTRIES = 1_000;
    /** Maximum decompressed size permitted per ZIP entry. */
    static final long MAX_ENTRY_BYTES = 50L * 1024L * 1024L;
    /** Maximum total decompressed size permitted across an ODS archive. */
    static final long MAX_TOTAL_BYTES = 100L * 1024L * 1024L;
    private static final int MAX_ROW_INDEX = 1_048_575;
    /** Maximum zero-based Excel/Calc column index. */
    static final int MAX_COL_INDEX = 16_383;
    private static final int MAX_SHEET_NAME_LEN = 31;
    private static final int MAX_SPACE_REPEAT = 1_024;
    private static final int BUFFER_SIZE = 8_192;
    private static final int DURATION_PARTS = 4;
    private static final int SECONDS_INDEX = 3;
    private static final double HOURS_PER_DAY = 24.0;
    private static final double MINUTES_PER_DAY = 1_440.0;
    private static final double SECONDS_PER_DAY = 86_400.0;
    private static final String OF_FORMULA_PREFIX = "of:=";
    private static final int FORMULA_BUFFER_SLACK = 8;

    private static final String PREFIX_MANIFEST = "manifest";
    private static final String PREFIX_OFFICE = "office";
    private static final String PREFIX_TABLE = "table";
    private static final String PREFIX_TEXT = "text";
    private static final String PREFIX_STYLE = "style";
    private static final String PREFIX_NUMBER = "number";
    private static final String ELEM_TABLE_ROW = "table-row";
    private static final String ELEM_TABLE_CELL = "table-cell";
    private static final String ATTR_NAME = "name";
    private static final String ATTR_VALUE_TYPE = "value-type";
    private static final String VALUE_BOOLEAN = "boolean";

    /** Automatic cell style name for ISO date cells. */
    static final String DATE_STYLE_NAME = "ce_date";
    /** Automatic cell style name for boolean cells. */
    static final String BOOL_STYLE_NAME = "ce_bool";
    private static final Pattern OF_REF_PATTERN = Pattern.compile("\\[([^\\]]+)]");
    private static final Pattern EXCEL_REF_PATTERN = Pattern.compile(
            "(?<![A-Za-z0-9_.\"])((?:(?:'(?:[^']|'')+'|[A-Za-z0-9_]+)!)?\\$?[A-Z]{1,3}\\$?\\d+"
                    + "(?::(?:(?:'(?:[^']|'')+'|[A-Za-z0-9_]+)!)?\\$?[A-Z]{1,3}\\$?\\d+)?)"
                    + "(?![A-Za-z0-9_(\"])");

    private OdsCodec() {
        // utility class
    }

    /**
     * Checks whether the given filename or path has an {@code .ods} extension (case-insensitive).
     *
     * @param name filename, path, or URL string
     * @return {@code true} if it ends with {@code .ods}
     */
    public static boolean isOdsFileName(String name) {
        return name != null && name.toLowerCase(Locale.ROOT).endsWith(ODS_EXTENSION);
    }

    /**
     * Creates a new empty workbook suitable for backing an {@code .ods} connection.
     *
     * @return empty {@link Workbook}
     */
    public static Workbook createEmptyWorkbook() {
        return new XSSFWorkbook();
    }

    /** Opens an {@code .ods} archive as a lazy StAX {@link StreamingRowSource}. */
    public static StreamingRowSource openRowStream(InputStream inputStream) throws IOException {
        return OdsRowStream.open(inputStream);
    }

    /**
     * Reads an {@code .ods} archive from the given stream into an Apache POI {@link Workbook}. Validates ZIP entry
     * names (rejecting duplicates and path traversal), enforces decompression size limits, validates mimetype if
     * present, and parses XML with XXE protections enabled.
     *
     * @param inputStream input stream of the {@code .ods} archive
     * @return populated {@link Workbook}
     * @throws IOException if the archive is malformed, unsafe, or cannot be read
     */
    public static Workbook readToWorkbook(InputStream inputStream) throws IOException {
        if (inputStream == null) {
            throw new IllegalArgumentException("inputStream must not be null");
        }
        ByteArrayOutputStream contentOut = new ByteArrayOutputStream();
        extractOdsContentXml(inputStream, contentOut);
        XSSFWorkbook workbook = new XSSFWorkbook();
        try {
            parseContentXml(contentOut.toByteArray(), workbook);
            return workbook;
        } catch (XMLStreamException e) {
            workbook.close();
            throw new IOException("Failed to parse ODS content.xml: " + e.getMessage(), e);
        } catch (IOException | RuntimeException e) {
            workbook.close();
            throw e;
        }
    }

    /** Validates an {@code .ods} ZIP archive and streams {@code content.xml} into {@code out}. */
    static void extractOdsContentXml(InputStream inputStream, OutputStream contentOut)
            throws IOException {
        boolean foundContent = false;
        String mimeType = null;
        long totalBytes = 0L;
        int entryCount = 0;
        Set<String> seenEntries = new HashSet<>();

        try (ZipInputStream zip = new ZipInputStream(inputStream, StandardCharsets.UTF_8)) {
            ZipEntry entry;
            while ((entry = zip.getNextEntry()) != null) {
                entryCount++;
                if (entryCount > MAX_ZIP_ENTRIES) {
                    throw new IOException(
                            "ODS archive exceeds maximum entry count: " + MAX_ZIP_ENTRIES);
                }
                String entryName = entry.getName();
                validateEntryName(entryName);
                if (!seenEntries.add(entryName)) {
                    throw new IOException("ODS archive contains duplicate entry: " + entryName);
                }
                long remaining = MAX_TOTAL_BYTES - totalBytes;
                if ("mimetype".equals(entryName)) {
                    ByteArrayOutputStream out = new ByteArrayOutputStream();
                    totalBytes += copyBounded(zip, out, MAX_ENTRY_BYTES, remaining);
                    mimeType = out.toString(StandardCharsets.UTF_8).trim();
                } else if ("content.xml".equals(entryName)) {
                    totalBytes += copyBounded(zip, contentOut, MAX_ENTRY_BYTES, remaining);
                    foundContent = true;
                } else {
                    totalBytes += copyBounded(zip, null, MAX_ENTRY_BYTES, remaining);
                }
                zip.closeEntry();
            }
        }

        if (mimeType != null && !ODS_MIME_TYPE.equals(mimeType)) {
            throw new IOException("Unsupported OpenDocument mimetype: " + mimeType);
        }
        if (!foundContent) {
            throw new IOException("Invalid ODS file: missing content.xml");
        }
    }

    /**
     * Writes an Apache POI {@link Workbook} as a valid OpenDocument Spreadsheet 1.2 ({@code .ods}) archive.
     *
     * @param workbook workbook to serialize
     * @param outputStream destination stream
     * @throws IOException if serialization fails
     */
    public static void writeFromWorkbook(Workbook workbook, OutputStream outputStream)
            throws IOException {
        if (workbook == null) {
            throw new IllegalArgumentException("workbook must not be null");
        }
        if (outputStream == null) {
            throw new IllegalArgumentException("outputStream must not be null");
        }
        try (ZipOutputStream zip = new ZipOutputStream(outputStream, StandardCharsets.UTF_8)) {
            // ODF spec requires 'mimetype' to be the first entry and stored uncompressed.
            writeStoredEntry(zip, "mimetype", ODS_MIME_TYPE.getBytes(StandardCharsets.UTF_8));
            writeDeflatedEntry(zip, "META-INF/manifest.xml", buildManifestXml());
            writeDeflatedEntry(zip, "styles.xml", buildStylesXml());
            writeDeflatedEntry(zip, "content.xml", buildContentXml(workbook));
        } catch (XMLStreamException e) {
            throw new IOException("Failed to generate ODS XML: " + e.getMessage(), e);
        }
    }

    /** Validates that a ZIP entry name is non-empty and free of traversal segments. */
    static void validateEntryName(String name) throws IOException {
        if (name == null || name.isEmpty() || name.indexOf('\0') >= 0
                || name.startsWith("/") || name.startsWith("\\")) {
            throw new IOException("ODS archive contains unsafe entry name: " + name);
        }
        String normalized = name.replace('\\', '/');
        if (SafePath.containsParentSegment(normalized)) {
            throw new IOException("ODS archive contains path traversal entry: " + name);
        }
    }

    /** Copies bytes from {@code in} to {@code out} while enforcing decompression size caps. */
    static long copyBounded(
            InputStream in, OutputStream out, long maxEntry, long maxRemaining) throws IOException {
        long limit = Math.min(maxEntry, maxRemaining);
        if (limit < 0) {
            throw new IOException("ODS archive exceeds maximum decompressed size");
        }
        byte[] buf = new byte[BUFFER_SIZE];
        long readTotal = 0L;
        int n;
        while ((n = in.read(buf)) != -1) {
            readTotal += n;
            if (readTotal > limit) {
                throw new IOException("ODS archive entry exceeds maximum allowed size");
            }
            if (out != null) {
                out.write(buf, 0, n);
            }
        }
        return readTotal;
    }

    private static void parseContentXml(byte[] contentXml, XSSFWorkbook workbook)
            throws XMLStreamException, IOException {
        // Configured inline so FindSecBugs intraprocedural XXE checks verify these flags.
        XMLInputFactory factory = XMLInputFactory.newInstance();
        SafeXml.hardenExternalAccess(factory);
        factory.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES, Boolean.FALSE);

        CellStyle dateStyle = workbook.createCellStyle();
        dateStyle.setDataFormat(workbook.createDataFormat().getFormat("yyyy-mm-dd"));

        try (ByteArrayInputStream bais = new ByteArrayInputStream(contentXml)) {
            XMLStreamReader reader =
                    factory.createXMLStreamReader(bais, StandardCharsets.UTF_8.name());
            try {
                readSpreadsheetBody(reader, workbook, dateStyle);
            } finally {
                reader.close();
            }
        }
    }

    private static void readSpreadsheetBody(
            XMLStreamReader reader, Workbook workbook, CellStyle dateStyle)
            throws XMLStreamException, IOException {
        ReadState state = new ReadState();
        while (reader.hasNext()) {
            int event = reader.next();
            if (event == XMLStreamConstants.DTD || event == XMLStreamConstants.ENTITY_REFERENCE) {
                throw new IOException(
                        "DTD declarations and entity references are forbidden in ODS XML");
            }
            if (event == XMLStreamConstants.START_ELEMENT) {
                handleStartElement(reader, workbook, state);
            } else if (event == XMLStreamConstants.CHARACTERS
                    || event == XMLStreamConstants.CDATA) {
                if (state.inTextP) {
                    state.textBuilder.append(reader.getText());
                }
            } else if (event == XMLStreamConstants.END_ELEMENT) {
                handleEndElement(reader, dateStyle, state);
            }
        }
    }

    private static void handleStartElement(
            XMLStreamReader reader, Workbook workbook, ReadState state) {
        String ns = reader.getNamespaceURI();
        String local = reader.getLocalName();
        if (NS_TABLE.equals(ns) && PREFIX_TABLE.equals(local)) {
            String rawName = reader.getAttributeValue(NS_TABLE, ATTR_NAME);
            String sheetName = sanitizeSheetName(rawName, workbook);
            state.currentSheet = workbook.createSheet(sheetName);
            state.rowIndex = 0;
        } else if (state.currentSheet != null
                && NS_TABLE.equals(ns) && ELEM_TABLE_ROW.equals(local)) {
            state.inRow = true;
            state.colIndex = 0;
            state.rowRepeat = parsePositiveInt(
                    reader.getAttributeValue(NS_TABLE, "number-rows-repeated"), 1);
        } else if (state.inRow && isCellElement(ns, local)) {
            state.beginCell(reader);
        } else if (state.inCell && NS_TEXT.equals(ns) && "p".equals(local)) {
            if (state.hasParagraph) {
                state.textBuilder.append('\n');
            }
            state.hasParagraph = true;
            state.inTextP = true;
        } else if (state.inTextP && NS_TEXT.equals(ns)) {
            appendTextWhitespace(reader, local, state.textBuilder);
        }
    }

    private static void appendTextWhitespace(
            XMLStreamReader reader, String local, StringBuilder textBuilder) {
        if ("s".equals(local)) {
            int spaces = Math.min(
                    parsePositiveInt(reader.getAttributeValue(NS_TEXT, "c"), 1), MAX_SPACE_REPEAT);
            textBuilder.append(" ".repeat(spaces));
        } else if ("tab".equals(local)) {
            textBuilder.append('\t');
        } else if ("line-break".equals(local)) {
            textBuilder.append('\n');
        }
    }

    private static void handleEndElement(
            XMLStreamReader reader, CellStyle dateStyle, ReadState state) throws IOException {
        String ns = reader.getNamespaceURI();
        String local = reader.getLocalName();
        if (state.inTextP && NS_TEXT.equals(ns) && "p".equals(local)) {
            state.inTextP = false;
        } else if (state.inCell && isCellElement(ns, local)) {
            flushCell(dateStyle, state);
        } else if (state.inRow && NS_TABLE.equals(ns) && ELEM_TABLE_ROW.equals(local)) {
            state.rowIndex = safeAdd(state.rowIndex, state.rowRepeat, MAX_ROW_INDEX + 1);
            state.inRow = false;
        } else if (NS_TABLE.equals(ns) && PREFIX_TABLE.equals(local)) {
            state.currentSheet = null;
        }
    }

    private static void flushCell(CellStyle dateStyle, ReadState state) throws IOException {
        String textValue = state.hasParagraph ? state.textBuilder.toString() : null;
        boolean hasText = textValue != null && !textValue.isEmpty();
        boolean hasContent = state.valueType != null || state.rawFormula != null || hasText;
        if (hasContent && state.currentSheet != null) {
            int safeRowRepeat = Math.min(state.rowRepeat, MAX_ROW_INDEX - state.rowIndex + 1);
            int safeColRepeat = Math.min(state.colRepeat, MAX_COL_INDEX - state.colIndex + 1);
            if (safeRowRepeat <= 0 || safeColRepeat <= 0) {
                throw new IOException("ODS sheet exceeds maximum spreadsheet dimensions");
            }
            for (int dr = 0; dr < safeRowRepeat; dr++) {
                int targetRowIdx = state.rowIndex + dr;
                Row row = state.currentSheet.getRow(targetRowIdx);
                if (row == null) {
                    row = state.currentSheet.createRow(targetRowIdx);
                }
                for (int dc = 0; dc < safeColRepeat; dc++) {
                    Cell cell = row.createCell(state.colIndex + dc);
                    populateCell(cell, dateStyle, state, textValue);
                }
            }
        }
        state.colIndex = safeAdd(state.colIndex, state.colRepeat, MAX_COL_INDEX + 1);
        state.inCell = false;
        state.inTextP = false;
    }

    private static boolean isCellElement(String ns, String local) {
        if (!NS_TABLE.equals(ns)) {
            return false;
        }
        return ELEM_TABLE_CELL.equals(local) || "covered-table-cell".equals(local);
    }

    private static void populateCell(
            Cell cell, CellStyle dateStyle, ReadState state, String textValue) {
        String valueType = state.valueType;
        boolean numericType = "float".equals(valueType)
                || "currency".equals(valueType)
                || "percentage".equals(valueType);
        if (numericType && state.rawValue != null && !state.rawValue.isEmpty()) {
            try {
                cell.setCellValue(Double.parseDouble(state.rawValue));
                return;
            } catch (NumberFormatException ignored) {
                // fall back to formula or text value below
            }
        } else if (VALUE_BOOLEAN.equals(valueType) && state.rawBool != null) {
            cell.setCellValue(Boolean.parseBoolean(state.rawBool));
            return;
        } else if ("date".equals(valueType)) {
            LocalDateTime dateTime = parseIsoDateTime(state.rawDate);
            if (dateTime != null) {
                cell.setCellValue(dateTime);
                cell.setCellStyle(dateStyle);
                return;
            }
        } else if ("time".equals(valueType)) {
            Double fraction = parseIsoDurationToDays(state.rawTime);
            if (fraction != null) {
                cell.setCellValue(fraction);
                return;
            }
        } else if ("string".equals(valueType)) {
            cell.setCellValue(textValue != null ? textValue : "");
            return;
        }

        if (state.rawFormula != null && !state.rawFormula.isEmpty()) {
            String excelFormula = convertOdfFormulaToExcel(state.rawFormula);
            if (excelFormula != null) {
                try {
                    cell.setCellFormula(excelFormula);
                    return;
                } catch (RuntimeException ignored) {
                    // fall back to cached display text
                }
            }
        }
        if (textValue != null && !textValue.isEmpty()) {
            cell.setCellValue(textValue);
        }
    }

    private static LocalDateTime parseIsoDateTime(String rawDate) {
        if (rawDate == null || rawDate.isEmpty()) {
            return null;
        }
        try {
            if (rawDate.contains("T")) {
                return LocalDateTime.parse(rawDate, DateTimeFormatter.ISO_LOCAL_DATE_TIME);
            }
            return LocalDate.parse(rawDate, DateTimeFormatter.ISO_LOCAL_DATE).atStartOfDay();
        } catch (DateTimeParseException e) {
            return null;
        }
    }

    private static Double parseIsoDurationToDays(String rawTime) {
        if (rawTime == null || rawTime.isEmpty()) {
            return null;
        }
        int idx = 0;
        double sign = 1.0;
        if (rawTime.charAt(idx) == '-') {
            sign = -1.0;
            idx++;
        }
        if (idx >= rawTime.length() || rawTime.charAt(idx) != 'P') {
            return null;
        }
        idx++;
        boolean inTime = false;
        double[] parts = new double[DURATION_PARTS]; // days, hours, minutes, seconds
        int numStart = -1;
        while (idx < rawTime.length()) {
            char ch = rawTime.charAt(idx);
            boolean isDigit = ch >= '0' && ch <= '9';
            boolean isDigitOrDot = isDigit || ch == '.';
            if (ch == 'T') {
                if (inTime || numStart >= 0) {
                    return null;
                }
                inTime = true;
            } else if (isDigitOrDot) {
                if (numStart < 0) {
                    numStart = idx;
                }
            } else {
                String token = numStart < 0 ? "" : rawTime.substring(numStart, idx);
                if (numStart < 0 || !assignDurationPart(token, ch, inTime, parts)) {
                    return null;
                }
                numStart = -1;
            }
            idx++;
        }
        if (numStart >= 0) {
            return null;
        }
        return sign * (parts[0]
                + parts[1] / HOURS_PER_DAY
                + parts[2] / MINUTES_PER_DAY
                + parts[SECONDS_INDEX] / SECONDS_PER_DAY);
    }

    private static boolean assignDurationPart(
            String numStr, char unit, boolean inTime, double[] parts) {
        double val;
        try {
            val = Double.parseDouble(numStr);
        } catch (NumberFormatException e) {
            return false;
        }
        if (!inTime) {
            if (unit != 'D') {
                return false;
            }
            parts[0] = val;
            return true;
        }
        switch (unit) {
            case 'H':
                parts[1] = val;
                return true;
            case 'M':
                parts[2] = val;
                return true;
            case 'S':
                parts[SECONDS_INDEX] = val;
                return true;
            default:
                return false;
        }
    }

    /** Converts an OpenFormula expression (e.g. {@code of:=[.A1]+[.B1]}) to Excel syntax. */
    static String convertOdfFormulaToExcel(String odfFormula) {
        if (odfFormula == null) {
            return null;
        }
        String trimmed = odfFormula.trim();
        if (trimmed.startsWith(OF_FORMULA_PREFIX)) {
            trimmed = trimmed.substring(OF_FORMULA_PREFIX.length());
        } else if (trimmed.startsWith("=")) {
            trimmed = trimmed.substring(1);
        }
        if (trimmed.isEmpty()) {
            return null;
        }
        return transformFormulaOutsideQuotes(trimmed, ';', ',', OdsCodec::replaceOdfRefs);
    }

    /** Converts an Excel formula expression (e.g. {@code A1+B1}) to OpenFormula syntax. */
    static String convertExcelFormulaToOdf(String excelFormula) {
        if (excelFormula == null || excelFormula.isEmpty()) {
            return null;
        }
        return OF_FORMULA_PREFIX + transformFormulaOutsideQuotes(
                excelFormula, ',', ';', OdsCodec::replaceExcelRefs);
    }

    private static String transformFormulaOutsideQuotes(
            String formula,
            char fromSep,
            char toSep,
            java.util.function.UnaryOperator<String> segmentTransform) {
        StringBuilder out = new StringBuilder(formula.length() + FORMULA_BUFFER_SLACK);
        StringBuilder segment = new StringBuilder();
        boolean inQuotes = false;
        int i = 0;
        while (i < formula.length()) {
            char ch = formula.charAt(i);
            if (inQuotes) {
                out.append(ch);
                if (ch == '"') {
                    if (i + 1 < formula.length() && formula.charAt(i + 1) == '"') {
                        out.append('"');
                        i++;
                    } else {
                        inQuotes = false;
                    }
                }
            } else if (ch == '"') {
                if (segment.length() > 0) {
                    out.append(segmentTransform.apply(segment.toString()));
                    segment.setLength(0);
                }
                inQuotes = true;
                out.append(ch);
            } else {
                segment.append(ch == fromSep ? toSep : ch);
            }
            i++;
        }
        if (segment.length() > 0) {
            out.append(segmentTransform.apply(segment.toString()));
        }
        return out.toString();
    }

    private static String replaceOdfRefs(String segment) {
        Matcher m = OF_REF_PATTERN.matcher(segment);
        StringBuilder sb = new StringBuilder();
        while (m.find()) {
            String body = m.group(1);
            int colon = findCharOutsideSingleQuotes(body, ':');
            String converted;
            if (colon >= 0) {
                converted = convertSingleOdfRef(body.substring(0, colon))
                        + ":"
                        + convertSingleOdfRef(body.substring(colon + 1));
            } else {
                converted = convertSingleOdfRef(body);
            }
            m.appendReplacement(sb, Matcher.quoteReplacement(converted));
        }
        m.appendTail(sb);
        return sb.toString();
    }

    private static String convertSingleOdfRef(String ref) {
        if (ref.startsWith(".")) {
            return ref.substring(1);
        }
        int dot = findCharOutsideSingleQuotes(ref, '.');
        if (dot <= 0) {
            return ref;
        }
        String sheet = ref.substring(0, dot);
        if (sheet.startsWith("$")) {
            sheet = sheet.substring(1);
        }
        return sheet + "!" + ref.substring(dot + 1);
    }

    private static String replaceExcelRefs(String segment) {
        Matcher m = EXCEL_REF_PATTERN.matcher(segment);
        StringBuilder sb = new StringBuilder();
        while (m.find()) {
            String ref = m.group(1);
            int colon = findCharOutsideSingleQuotes(ref, ':');
            String converted;
            if (colon >= 0) {
                converted = "["
                        + convertSingleExcelRef(ref.substring(0, colon))
                        + ":"
                        + convertSingleExcelRef(ref.substring(colon + 1))
                        + "]";
            } else {
                converted = "[" + convertSingleExcelRef(ref) + "]";
            }
            m.appendReplacement(sb, Matcher.quoteReplacement(converted));
        }
        m.appendTail(sb);
        return sb.toString();
    }

    private static String convertSingleExcelRef(String ref) {
        int bang = findCharOutsideSingleQuotes(ref, '!');
        if (bang >= 0) {
            return "$" + ref.substring(0, bang) + "." + ref.substring(bang + 1);
        }
        return "." + ref;
    }

    private static int findCharOutsideSingleQuotes(String text, char target) {
        boolean inSingle = false;
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (inSingle) {
                if (ch == '\'') {
                    if (i + 1 < text.length() && text.charAt(i + 1) == '\'') {
                        i++;
                    } else {
                        inSingle = false;
                    }
                }
            } else if (ch == '\'') {
                inSingle = true;
            } else if (ch == target) {
                return i;
            }
        }
        return -1;
    }

    /** Sanitizes and deduplicates an ODF sheet name against {@code usedNames}. */
    static String sanitizeSheetName(String rawName, Set<String> usedNames) {
        boolean blank = rawName == null || rawName.trim().isEmpty();
        String name = blank ? "Sheet" + (usedNames.size() + 1) : rawName.trim();
        if (name.length() > MAX_SHEET_NAME_LEN) {
            name = name.substring(0, MAX_SHEET_NAME_LEN);
        }
        String candidate = name;
        int suffix = 1;
        while (!usedNames.add(candidate)) {
            String ext = "_" + suffix;
            int baseLen = Math.min(name.length(), MAX_SHEET_NAME_LEN - ext.length());
            candidate = name.substring(0, baseLen) + ext;
            suffix++;
        }
        return candidate;
    }

    private static String sanitizeSheetName(String rawName, Workbook workbook) {
        Set<String> existing = new HashSet<>();
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            existing.add(workbook.getSheetName(i));
        }
        return sanitizeSheetName(rawName, existing);
    }

    /** Parses a positive integer attribute, returning {@code defaultValue} otherwise. */
    static int parsePositiveInt(String raw, int defaultValue) {
        if (raw == null || raw.isEmpty()) {
            return defaultValue;
        }
        try {
            int val = Integer.parseInt(raw);
            return val > 0 ? val : defaultValue;
        } catch (NumberFormatException e) {
            return defaultValue;
        }
    }

    private static int safeAdd(int current, int delta, int cap) {
        long sum = (long) current + (long) delta;
        return sum > cap ? cap : (int) sum;
    }

    /** Writes an uncompressed {@code STORED} entry (required for ODF {@code mimetype}). */
    static void writeStoredEntry(ZipOutputStream zip, String name, byte[] data)
            throws IOException {
        ZipEntry entry = new ZipEntry(name);
        entry.setMethod(ZipEntry.STORED);
        entry.setSize(data.length);
        entry.setCompressedSize(data.length);
        CRC32 crc = new CRC32();
        crc.update(data);
        entry.setCrc(crc.getValue());
        zip.putNextEntry(entry);
        zip.write(data);
        zip.closeEntry();
    }

    /** Writes a compressed {@code DEFLATED} entry into an ODS ZIP archive. */
    static void writeDeflatedEntry(ZipOutputStream zip, String name, byte[] data)
            throws IOException {
        ZipEntry entry = new ZipEntry(name);
        zip.putNextEntry(entry);
        zip.write(data);
        zip.closeEntry();
    }

    @FunctionalInterface
    private interface XmlWriterAction {
        void write(XMLStreamWriter writer) throws XMLStreamException;
    }

    private static byte[] writeXmlDocument(XmlWriterAction action) throws XMLStreamException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        XMLOutputFactory factory = SafeXml.createOutputFactory();
        XMLStreamWriter w = factory.createXMLStreamWriter(out, StandardCharsets.UTF_8.name());
        w.writeStartDocument(StandardCharsets.UTF_8.name(), "1.0");
        action.write(w);
        w.writeEndDocument();
        w.flush();
        w.close();
        return out.toByteArray();
    }

    /** Builds the {@code META-INF/manifest.xml} document for an ODF 1.2 spreadsheet. */
    static byte[] buildManifestXml() throws XMLStreamException {
        return writeXmlDocument(w -> {
            w.writeStartElement(PREFIX_MANIFEST, PREFIX_MANIFEST, NS_MANIFEST);
            w.writeNamespace(PREFIX_MANIFEST, NS_MANIFEST);
            w.writeAttribute(NS_MANIFEST, "version", "1.2");
            writeManifestEntry(w, "/", ODS_MIME_TYPE);
            writeManifestEntry(w, "content.xml", "text/xml");
            writeManifestEntry(w, "styles.xml", "text/xml");
            w.writeEndElement();
        });
    }

    private static void writeManifestEntry(XMLStreamWriter w, String fullPath, String mediaType)
            throws XMLStreamException {
        w.writeEmptyElement(PREFIX_MANIFEST, "file-entry", NS_MANIFEST);
        w.writeAttribute(NS_MANIFEST, "full-path", fullPath);
        w.writeAttribute(NS_MANIFEST, "media-type", mediaType);
    }

    /** Builds the minimal {@code styles.xml} document for an ODF 1.2 spreadsheet. */
    static byte[] buildStylesXml() throws XMLStreamException {
        return writeXmlDocument(w -> {
            w.writeStartElement(PREFIX_OFFICE, "document-styles", NS_OFFICE);
            w.writeNamespace(PREFIX_OFFICE, NS_OFFICE);
            w.writeAttribute(NS_OFFICE, "version", "1.2");
            w.writeEmptyElement(PREFIX_OFFICE, "styles", NS_OFFICE);
            w.writeEndElement();
        });
    }

    private static byte[] buildContentXml(Workbook workbook) throws XMLStreamException {
        FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
        return writeXmlDocument(w -> {
            w.writeStartElement(PREFIX_OFFICE, "document-content", NS_OFFICE);
            w.writeNamespace(PREFIX_OFFICE, NS_OFFICE);
            w.writeNamespace(PREFIX_TABLE, NS_TABLE);
            w.writeNamespace(PREFIX_TEXT, NS_TEXT);
            w.writeNamespace(PREFIX_STYLE, NS_STYLE);
            w.writeNamespace(PREFIX_NUMBER, NS_NUMBER);
            w.writeNamespace("of", NS_OF);
            w.writeNamespace("calcext", NS_CALCEXT);
            w.writeAttribute(NS_OFFICE, "version", "1.2");

            writeAutomaticStyles(w);

            w.writeStartElement(PREFIX_OFFICE, "body", NS_OFFICE);
            w.writeStartElement(PREFIX_OFFICE, "spreadsheet", NS_OFFICE);

            for (int s = 0; s < workbook.getNumberOfSheets(); s++) {
                writeSheet(w, workbook.getSheetAt(s), evaluator);
            }

            w.writeEndElement();
            w.writeEndElement();
            w.writeEndElement();
        });
    }

    private static void writeAutomaticStyles(XMLStreamWriter w) throws XMLStreamException {
        // Automatic styles referenced by content.xml cells must be declared in content.xml so
        // LibreOffice Calc preserves date formatting and boolean cell types on re-save.
        w.writeStartElement(PREFIX_OFFICE, "automatic-styles", NS_OFFICE);

        w.writeStartElement(PREFIX_NUMBER, "date-style", NS_NUMBER);
        w.writeAttribute(NS_STYLE, ATTR_NAME, "N100");
        w.writeEmptyElement(PREFIX_NUMBER, "year", NS_NUMBER);
        w.writeAttribute(NS_NUMBER, PREFIX_STYLE, "long");
        w.writeStartElement(PREFIX_NUMBER, PREFIX_TEXT, NS_NUMBER);
        w.writeCharacters("-");
        w.writeEndElement();
        w.writeEmptyElement(PREFIX_NUMBER, "month", NS_NUMBER);
        w.writeAttribute(NS_NUMBER, PREFIX_STYLE, "long");
        w.writeStartElement(PREFIX_NUMBER, PREFIX_TEXT, NS_NUMBER);
        w.writeCharacters("-");
        w.writeEndElement();
        w.writeEmptyElement(PREFIX_NUMBER, "day", NS_NUMBER);
        w.writeAttribute(NS_NUMBER, PREFIX_STYLE, "long");
        w.writeEndElement();

        w.writeStartElement(PREFIX_NUMBER, "boolean-style", NS_NUMBER);
        w.writeAttribute(NS_STYLE, ATTR_NAME, "N101");
        w.writeEmptyElement(PREFIX_NUMBER, VALUE_BOOLEAN, NS_NUMBER);
        w.writeEndElement();

        w.writeEmptyElement(PREFIX_STYLE, PREFIX_STYLE, NS_STYLE);
        w.writeAttribute(NS_STYLE, ATTR_NAME, DATE_STYLE_NAME);
        w.writeAttribute(NS_STYLE, "family", ELEM_TABLE_CELL);
        w.writeAttribute(NS_STYLE, "data-style-name", "N100");

        w.writeEmptyElement(PREFIX_STYLE, PREFIX_STYLE, NS_STYLE);
        w.writeAttribute(NS_STYLE, ATTR_NAME, BOOL_STYLE_NAME);
        w.writeAttribute(NS_STYLE, "family", ELEM_TABLE_CELL);
        w.writeAttribute(NS_STYLE, "data-style-name", "N101");

        w.writeEndElement();
    }

    private static void writeSheet(XMLStreamWriter w, Sheet sheet, FormulaEvaluator evaluator)
            throws XMLStreamException {
        w.writeStartElement(PREFIX_TABLE, PREFIX_TABLE, NS_TABLE);
        w.writeAttribute(NS_TABLE, ATTR_NAME, sheet.getSheetName());

        int lastRow = sheet.getLastRowNum();
        if (sheet.getPhysicalNumberOfRows() > 0) {
            int r = 0;
            while (r <= lastRow) {
                Row row = sheet.getRow(r);
                if (row == null) {
                    int emptyCount = 1;
                    while (r + emptyCount <= lastRow && sheet.getRow(r + emptyCount) == null) {
                        emptyCount++;
                    }
                    w.writeStartElement(PREFIX_TABLE, ELEM_TABLE_ROW, NS_TABLE);
                    if (emptyCount > 1) {
                        w.writeAttribute(
                                NS_TABLE, "number-rows-repeated", Integer.toString(emptyCount));
                    }
                    w.writeEmptyElement(PREFIX_TABLE, ELEM_TABLE_CELL, NS_TABLE);
                    w.writeEndElement();
                    r += emptyCount;
                } else {
                    writeRow(w, row, evaluator);
                    r++;
                }
            }
        }

        w.writeEndElement();
    }

    private static void writeRow(XMLStreamWriter w, Row row, FormulaEvaluator evaluator)
            throws XMLStreamException {
        w.writeStartElement(PREFIX_TABLE, ELEM_TABLE_ROW, NS_TABLE);
        short lastCell = row.getLastCellNum();
        int c = 0;
        while (c < lastCell) {
            Cell cell = row.getCell(c);
            if (cell == null || cell.getCellType() == CellType.BLANK) {
                int emptyCount = 1;
                while (c + emptyCount < lastCell) {
                    Cell next = row.getCell(c + emptyCount);
                    if (next == null || next.getCellType() == CellType.BLANK) {
                        emptyCount++;
                    } else {
                        break;
                    }
                }
                w.writeEmptyElement(PREFIX_TABLE, ELEM_TABLE_CELL, NS_TABLE);
                if (emptyCount > 1) {
                    w.writeAttribute(
                            NS_TABLE, "number-columns-repeated", Integer.toString(emptyCount));
                }
                c += emptyCount;
            } else {
                writeCell(w, cell, evaluator);
                c++;
            }
        }
        w.writeEndElement();
    }

    private static void writeCell(XMLStreamWriter w, Cell cell, FormulaEvaluator evaluator)
            throws XMLStreamException {
        w.writeStartElement(PREFIX_TABLE, ELEM_TABLE_CELL, NS_TABLE);
        CellType type = cell.getCellType();
        if (type == CellType.FORMULA) {
            String odfFormula = convertExcelFormulaToOdf(cell.getCellFormula());
            if (odfFormula != null) {
                w.writeAttribute(NS_TABLE, "formula", odfFormula);
            }
            try {
                CellValue evaluated = evaluator.evaluate(cell);
                if (evaluated != null) {
                    writeTypedValue(
                            w,
                            evaluated.getCellType(),
                            evaluated.getNumberValue(),
                            evaluated.getBooleanValue(),
                            evaluated.getStringValue(),
                            DateUtil.isCellDateFormatted(cell));
                }
            } catch (RuntimeException ignored) {
                // leave cached value empty if formula cannot be evaluated here
            }
        } else {
            switch (type) {
                case NUMERIC:
                    if (DateUtil.isCellDateFormatted(cell)) {
                        writeDateValue(w, cell.getLocalDateTimeCellValue().toLocalDate());
                    } else {
                        writeFloatValue(w, cell.getNumericCellValue());
                    }
                    break;
                case BOOLEAN:
                    writeBooleanValue(w, cell.getBooleanCellValue());
                    break;
                case STRING:
                    writeStringValue(w, cell.getStringCellValue());
                    break;
                default:
                    break;
            }
        }
        w.writeEndElement();
    }

    private static void writeTypedValue(
            XMLStreamWriter w,
            CellType type,
            double numVal,
            boolean boolVal,
            String strVal,
            boolean isDate)
            throws XMLStreamException {
        switch (type) {
            case NUMERIC:
                if (isDate) {
                    writeDateValue(w, DateUtil.getLocalDateTime(numVal).toLocalDate());
                } else {
                    writeFloatValue(w, numVal);
                }
                break;
            case BOOLEAN:
                writeBooleanValue(w, boolVal);
                break;
            case STRING:
                writeStringValue(w, strVal != null ? strVal : "");
                break;
            default:
                break;
        }
    }

    /** Writes a numeric {@code float} cell value and Calc extension attributes. */
    static void writeFloatValue(XMLStreamWriter w, double value) throws XMLStreamException {
        String str = Double.toString(value);
        w.writeAttribute(NS_OFFICE, ATTR_VALUE_TYPE, "float");
        w.writeAttribute(NS_OFFICE, "value", str);
        w.writeAttribute(NS_CALCEXT, ATTR_VALUE_TYPE, "float");
        w.writeStartElement(PREFIX_TEXT, "p", NS_TEXT);
        w.writeCharacters(str);
        w.writeEndElement();
    }

    /** Writes a {@code boolean} cell value and Calc extension attributes. */
    static void writeBooleanValue(XMLStreamWriter w, boolean value)
            throws XMLStreamException {
        String str = Boolean.toString(value);
        w.writeAttribute(NS_TABLE, "style-name", BOOL_STYLE_NAME);
        w.writeAttribute(NS_OFFICE, ATTR_VALUE_TYPE, VALUE_BOOLEAN);
        w.writeAttribute(NS_OFFICE, "boolean-value", str);
        w.writeAttribute(NS_CALCEXT, ATTR_VALUE_TYPE, VALUE_BOOLEAN);
        w.writeStartElement(PREFIX_TEXT, "p", NS_TEXT);
        w.writeCharacters(value ? "TRUE" : "FALSE");
        w.writeEndElement();
    }

    /** Writes an ISO {@code date} cell value and Calc extension attributes. */
    static void writeDateValue(XMLStreamWriter w, LocalDate date)
            throws XMLStreamException {
        String iso = date.format(DateTimeFormatter.ISO_LOCAL_DATE);
        w.writeAttribute(NS_TABLE, "style-name", DATE_STYLE_NAME);
        w.writeAttribute(NS_OFFICE, ATTR_VALUE_TYPE, "date");
        w.writeAttribute(NS_OFFICE, "date-value", iso);
        w.writeAttribute(NS_CALCEXT, ATTR_VALUE_TYPE, "date");
        w.writeStartElement(PREFIX_TEXT, "p", NS_TEXT);
        w.writeCharacters(iso);
        w.writeEndElement();
    }

    /** Writes a {@code string} cell value split into {@code text:p} paragraphs. */
    static void writeStringValue(XMLStreamWriter w, String value)
            throws XMLStreamException {
        w.writeAttribute(NS_OFFICE, ATTR_VALUE_TYPE, "string");
        w.writeAttribute(NS_CALCEXT, ATTR_VALUE_TYPE, "string");
        String[] lines = value.split("\n", -1);
        for (String line : lines) {
            w.writeStartElement(PREFIX_TEXT, "p", NS_TEXT);
            w.writeCharacters(line);
            w.writeEndElement();
        }
    }

    private static final class ReadState {
        private final StringBuilder textBuilder = new StringBuilder();
        private Sheet currentSheet;
        private int rowIndex;
        private int rowRepeat = 1;
        private int colIndex;
        private int colRepeat = 1;
        private boolean inRow;
        private boolean inCell;
        private boolean inTextP;
        private boolean hasParagraph;
        private String valueType;
        private String rawValue;
        private String rawBool;
        private String rawDate;
        private String rawTime;
        private String rawFormula;

        private void beginCell(XMLStreamReader reader) {
            inCell = true;
            colRepeat = parsePositiveInt(
                    reader.getAttributeValue(NS_TABLE, "number-columns-repeated"), 1);
            valueType = reader.getAttributeValue(NS_OFFICE, ATTR_VALUE_TYPE);
            rawValue = reader.getAttributeValue(NS_OFFICE, "value");
            rawBool = reader.getAttributeValue(NS_OFFICE, "boolean-value");
            rawDate = reader.getAttributeValue(NS_OFFICE, "date-value");
            rawTime = reader.getAttributeValue(NS_OFFICE, "time-value");
            rawFormula = reader.getAttributeValue(NS_TABLE, "formula");
            textBuilder.setLength(0);
            hasParagraph = false;
        }
    }
}
