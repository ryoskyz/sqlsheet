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
import com.sqlsheet.stream.XlsRowStream;
import com.sqlsheet.util.SafeXml;
import java.io.BufferedInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Date;
import java.sql.SQLException;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashSet;
import java.util.Iterator;
import java.util.List;
import java.util.NoSuchElementException;
import java.util.Set;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamReader;

/**
 * Lazy StAX {@link StreamingRowSource} for LibreOffice Calc ({@code .ods}) files.
 */
final class OdsRowStream implements StreamingRowSource {

    private static final int MAX_STREAMING_ROW_REPEAT = 1_000;

    private final Path contentXmlFile;
    private final List<String> sheetNames;

    private OdsRowStream(Path contentXmlFile, List<String> sheetNames) {
        this.contentXmlFile = contentXmlFile;
        this.sheetNames = Collections.unmodifiableList(sheetNames);
    }

    /** Opens an {@code .ods} stream for lazy StAX row iteration. */
    static OdsRowStream open(InputStream inputStream) throws IOException {
        if (inputStream == null) {
            throw new IllegalArgumentException("inputStream must not be null");
        }
        Path tempXml = Files.createTempFile("sqlsheet-ods-stream-", ".xml");
        try {
            try (OutputStream out = Files.newOutputStream(tempXml)) {
                OdsCodec.extractOdsContentXml(inputStream, out);
            }
            return new OdsRowStream(tempXml, scanSheetNames(tempXml));
        } catch (IOException | XMLStreamException e) {
            Files.deleteIfExists(tempXml);
            throw e instanceof IOException ? (IOException) e
                    : new IOException("Failed to parse ODS content.xml: " + e.getMessage(), e);
        }
    }

    private static XMLStreamReader createReader(InputStream in) throws XMLStreamException {
        XMLInputFactory factory = XMLInputFactory.newInstance();
        factory.setProperty(XMLInputFactory.IS_SUPPORTING_EXTERNAL_ENTITIES, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.IS_REPLACING_ENTITY_REFERENCES, Boolean.FALSE);
        factory.setProperty(XMLInputFactory.SUPPORT_DTD, Boolean.FALSE);
        SafeXml.hardenExternalAccess(factory);
        return factory.createXMLStreamReader(in, StandardCharsets.UTF_8.name());
    }

    private static List<String> scanSheetNames(Path contentXml)
            throws IOException, XMLStreamException {
        List<String> names = new ArrayList<>();
        Set<String> seen = new HashSet<>();
        try (InputStream in = new BufferedInputStream(Files.newInputStream(contentXml))) {
            XMLStreamReader r = createReader(in);
            while (r.hasNext()) {
                if (r.next() == XMLStreamConstants.START_ELEMENT
                        && "table".equals(r.getLocalName())
                        && OdsCodec.NS_TABLE.equals(r.getNamespaceURI())) {
                    names.add(OdsCodec.sanitizeSheetName(
                            r.getAttributeValue(OdsCodec.NS_TABLE, "name"), seen));
                }
            }
            r.close();
        }
        return names;
    }

    @Override
    public List<String> getSheetNames() {
        return sheetNames;
    }

    @Override
    public Iterator<Object[]> openSheet(String sheetName) throws SQLException, IOException {
        String matched = XlsRowStream.findSheetName(sheetNames, sheetName);
        return new OdsRowIterator(contentXmlFile, matched);
    }

    @Override
    public void close() throws IOException {
        Files.deleteIfExists(contentXmlFile);
    }

    private static final class OdsRowIterator implements Iterator<Object[]> {
        private final InputStream in;
        private final XMLStreamReader reader;
        private final String targetSheet;
        private final Set<String> seenNames = new HashSet<>();
        private boolean inTarget;
        private boolean done;
        private Object[] pendingRow;
        private int pendingRepeat;

        private OdsRowIterator(Path xmlFile, String targetSheet) throws IOException {
            this.targetSheet = targetSheet;
            this.in = new BufferedInputStream(Files.newInputStream(xmlFile));
            try {
                this.reader = createReader(in);
            } catch (XMLStreamException e) {
                throw new IOException("Failed to stream ODS sheet: " + targetSheet, e);
            }
        }

        private void closeQuietly() {
            done = true;
            try {
                reader.close();
                in.close();
            } catch (XMLStreamException | IOException ignored) {
                // ignore cleanup errors
            }
        }

        private void advance() {
            pendingRow = null;
            try {
                readUntilNextRow();
            } catch (XMLStreamException e) {
                closeQuietly();
                throw new IllegalStateException("Failed to read ODS row: " + e.getMessage(), e);
            }
        }

        private void readUntilNextRow() throws XMLStreamException {
            List<Object> cells = null;
            String valueType = null;
            String rawValue = null;
            String dateValue = null;
            String boolValue = null;
            int colRepeat = 1;
            int rowRepeat = 1;
            boolean inText = false;
            StringBuilder text = new StringBuilder();

            while (reader.hasNext()) {
                int ev = reader.next();
                if (ev == XMLStreamConstants.START_ELEMENT) {
                    String local = reader.getLocalName();
                    String ns = reader.getNamespaceURI();
                    if (OdsCodec.NS_TABLE.equals(ns) && "table".equals(local)) {
                        inTarget = targetSheet.equals(OdsCodec.sanitizeSheetName(
                                reader.getAttributeValue(OdsCodec.NS_TABLE, "name"), seenNames));
                    } else if (inTarget && OdsCodec.NS_TABLE.equals(ns)
                            && "table-row".equals(local)) {
                        cells = new ArrayList<>();
                        rowRepeat = OdsCodec.parsePositiveInt(
                                reader.getAttributeValue(OdsCodec.NS_TABLE, "number-rows-repeated"),
                                1);
                    } else if (cells != null && isCell(ns, local)) {
                        valueType = reader.getAttributeValue(OdsCodec.NS_OFFICE, "value-type");
                        rawValue = reader.getAttributeValue(OdsCodec.NS_OFFICE, "value");
                        dateValue = reader.getAttributeValue(OdsCodec.NS_OFFICE, "date-value");
                        boolValue = reader.getAttributeValue(OdsCodec.NS_OFFICE, "boolean-value");
                        colRepeat = Math.min(OdsCodec.parsePositiveInt(
                                reader.getAttributeValue(
                                        OdsCodec.NS_TABLE, "number-columns-repeated"),
                                1),
                                OdsCodec.MAX_COL_INDEX + 1);
                        text.setLength(0);
                    } else if (cells != null && OdsCodec.NS_TEXT.equals(ns) && "p".equals(local)) {
                        if (text.length() > 0) {
                            text.append('\n');
                        }
                        inText = true;
                    }
                } else if (ev == XMLStreamConstants.CHARACTERS && inText) {
                    text.append(reader.getText());
                } else if (ev == XMLStreamConstants.END_ELEMENT) {
                    String local = reader.getLocalName();
                    String ns = reader.getNamespaceURI();
                    if (OdsCodec.NS_TEXT.equals(ns) && "p".equals(local)) {
                        inText = false;
                    } else if (cells != null && isCell(ns, local)) {
                        Object parsed =
                                parseCell(valueType, rawValue, dateValue, boolValue, text.toString());
                        int limit = Math.min(cells.size() + colRepeat, OdsCodec.MAX_COL_INDEX + 1);
                        while (cells.size() < limit) {
                            cells.add(parsed);
                        }
                    } else if (cells != null && OdsCodec.NS_TABLE.equals(ns)
                            && "table-row".equals(local)) {
                        pendingRow = cells.toArray(new Object[0]);
                        pendingRepeat =
                                Math.min(Math.max(rowRepeat - 1, 0), MAX_STREAMING_ROW_REPEAT);
                        return;
                    } else if (inTarget && OdsCodec.NS_TABLE.equals(ns) && "table".equals(local)) {
                        closeQuietly();
                        return;
                    }
                }
            }
            closeQuietly();
        }

        private static boolean isCell(String ns, String local) {
            return OdsCodec.NS_TABLE.equals(ns)
                    && ("table-cell".equals(local) || "covered-table-cell".equals(local));
        }

        private static Object parseCell(
                String valueType, String rawValue, String dateValue, String boolValue, String text) {
            String fallback = text.isEmpty() ? null : text;
            if ("float".equals(valueType)
                    || "currency".equals(valueType)
                    || "percentage".equals(valueType)) {
                return parseDouble(rawValue, fallback);
            }
            if ("boolean".equals(valueType)) {
                return boolValue != null && !boolValue.isEmpty()
                        ? Boolean.valueOf(boolValue)
                        : fallback;
            }
            if ("date".equals(valueType) && dateValue != null && !dateValue.isEmpty()) {
                return parseDate(dateValue, fallback);
            }
            return fallback;
        }

        private static Object parseDouble(String raw, String fallback) {
            if (raw == null || raw.isEmpty()) {
                return fallback;
            }
            try {
                return Double.valueOf(raw);
            } catch (NumberFormatException ignored) {
                return fallback;
            }
        }

        private static Object parseDate(String raw, String fallback) {
            try {
                LocalDate ld = raw.contains("T")
                        ? LocalDateTime.parse(raw).toLocalDate()
                        : LocalDate.parse(raw);
                return Date.valueOf(ld);
            } catch (RuntimeException ignored) {
                return fallback;
            }
        }

        @Override
        public boolean hasNext() {
            if (pendingRow == null && !done) {
                advance();
            }
            return pendingRow != null;
        }

        @Override
        public Object[] next() {
            if (!hasNext()) {
                throw new NoSuchElementException();
            }
            Object[] row = pendingRow;
            if (pendingRepeat > 0) {
                pendingRepeat--;
            } else {
                pendingRow = null;
            }
            return row;
        }
    }
}
