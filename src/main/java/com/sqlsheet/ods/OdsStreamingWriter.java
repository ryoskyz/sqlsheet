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

import com.sqlsheet.util.SafeXml;
import java.io.BufferedOutputStream;
import java.io.Closeable;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.Instant;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.XMLStreamWriter;

/**
 * Constant-memory streaming writer for LibreOffice Calc ({@code .ods}) archives.
 *
 * <p>
 * Each worksheet's rows are written directly to a temporary XML fragment file on disk using StAX and assembled into the
 * final ZIP archive on {@link #writeTo(OutputStream)}.
 */
public final class OdsStreamingWriter implements Closeable {

    private static final String PREFIX_TABLE = "table";

    @FunctionalInterface
    private interface XmlAction {
        void run() throws XMLStreamException;
    }

    private final List<SheetFile> sheets = new ArrayList<>();
    private final XMLOutputFactory outputFactory = SafeXml.createOutputFactory();
    private SheetFile activeSheet;
    private int activeColumnCount = -1;

    private static void runXml(XmlAction action) throws IOException {
        try {
            action.run();
        } catch (XMLStreamException e) {
            throw new IOException("ODS streaming XML error: " + e.getMessage(), e);
        }
    }

    /** Creates a new streaming ODS worksheet with the given header columns. */
    public void createTable(String tableName, List<String> columns) throws IOException {
        finishActiveSheet();
        Path tempFile = Files.createTempFile("sqlsheet-ods-ws-", ".xml");
        OutputStream out = new BufferedOutputStream(Files.newOutputStream(tempFile));
        boolean stored = false;
        try {
            XMLStreamWriter writer =
                    outputFactory.createXMLStreamWriter(out, StandardCharsets.UTF_8.name());
            writer.setPrefix("office", OdsCodec.NS_OFFICE);
            writer.setPrefix(PREFIX_TABLE, OdsCodec.NS_TABLE);
            writer.setPrefix("text", OdsCodec.NS_TEXT);
            writer.setPrefix("calcext", OdsCodec.NS_CALCEXT);
            writer.writeStartElement(PREFIX_TABLE, PREFIX_TABLE, OdsCodec.NS_TABLE);
            writer.writeAttribute(OdsCodec.NS_TABLE, "name", tableName);
            SheetFile sheet = new SheetFile(tempFile, out, writer);
            sheets.add(sheet);
            activeSheet = sheet;
            stored = true;
        } catch (XMLStreamException e) {
            throw new IOException("ODS streaming XML error: " + e.getMessage(), e);
        } finally {
            if (!stored) {
                out.close();
                Files.deleteIfExists(tempFile);
            }
        }
        appendRow(new ArrayList<>(columns));
        activeColumnCount = columns.size();
    }

    /** Returns the header column count of the active worksheet, or {@code -1} if none. */
    public int getActiveColumnCount() {
        return activeColumnCount;
    }

    /** Appends a single row directly to the active worksheet fragment file. */
    public void appendRow(List<Object> values) throws IOException {
        if (activeSheet == null) {
            throw new IOException("No active ODS worksheet. Execute CREATE TABLE first.");
        }
        XMLStreamWriter w = activeSheet.writer;
        runXml(() -> {
            w.writeStartElement(PREFIX_TABLE, "table-row", OdsCodec.NS_TABLE);
            for (Object val : values) {
                writeCellValue(w, val);
            }
            w.writeEndElement();
        });
    }

    @SuppressWarnings("JavaUtilDate") // JDBC java.util.Date requires epoch millis
    private static void writeCellValue(XMLStreamWriter w, Object value) throws XMLStreamException {
        if (value == null) {
            w.writeEmptyElement(PREFIX_TABLE, "table-cell", OdsCodec.NS_TABLE);
            return;
        }
        w.writeStartElement(PREFIX_TABLE, "table-cell", OdsCodec.NS_TABLE);
        if (value instanceof Number) {
            OdsCodec.writeFloatValue(w, ((Number) value).doubleValue());
        } else if (value instanceof Boolean) {
            OdsCodec.writeBooleanValue(w, (Boolean) value);
        } else if (value instanceof java.sql.Date) {
            OdsCodec.writeDateValue(w, ((java.sql.Date) value).toLocalDate());
        } else if (value instanceof Date) {
            LocalDate localDate = Instant.ofEpochMilli(((Date) value).getTime())
                    .atZone(ZoneId.systemDefault())
                    .toLocalDate();
            OdsCodec.writeDateValue(w, localDate);
        } else {
            OdsCodec.writeStringValue(w, String.valueOf(value));
        }
        w.writeEndElement();
    }

    /** Assembles the complete ODF 1.2 archive into {@code destination} streaming sheet fragments. */
    public void writeTo(OutputStream destination) throws IOException {
        finishActiveSheet();
        byte[][] meta = new byte[2][];
        runXml(() -> {
            meta[0] = OdsCodec.buildManifestXml();
            meta[1] = OdsCodec.buildStylesXml();
        });
        try (ZipOutputStream zip = new ZipOutputStream(destination, StandardCharsets.UTF_8)) {
            OdsCodec.writeStoredEntry(
                    zip, "mimetype", OdsCodec.ODS_MIME_TYPE.getBytes(StandardCharsets.UTF_8));
            OdsCodec.writeDeflatedEntry(zip, "META-INF/manifest.xml", meta[0]);
            OdsCodec.writeDeflatedEntry(zip, "styles.xml", meta[1]);

            zip.putNextEntry(new ZipEntry("content.xml"));
            writeContentPrefix(zip);
            for (SheetFile sheet : sheets) {
                try (InputStream in = Files.newInputStream(sheet.path)) {
                    in.transferTo(zip);
                }
            }
            zip.write("</office:spreadsheet></office:body></office:document-content>"
                    .getBytes(StandardCharsets.UTF_8));
            zip.closeEntry();
        }
    }

    private void writeContentPrefix(OutputStream out) throws IOException {
        String prefix = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
                + "<office:document-content"
                + " xmlns:office=\"" + OdsCodec.NS_OFFICE + "\""
                + " xmlns:table=\"" + OdsCodec.NS_TABLE + "\""
                + " xmlns:text=\"" + OdsCodec.NS_TEXT + "\""
                + " xmlns:style=\"" + OdsCodec.NS_STYLE + "\""
                + " xmlns:number=\"" + OdsCodec.NS_NUMBER + "\""
                + " xmlns:of=\"" + OdsCodec.NS_OF + "\""
                + " xmlns:calcext=\"" + OdsCodec.NS_CALCEXT + "\""
                + " office:version=\"1.2\">"
                + "<office:automatic-styles>"
                + "<number:date-style style:name=\"N100\">"
                + "<number:year number:style=\"long\"/><number:text>-</number:text>"
                + "<number:month number:style=\"long\"/><number:text>-</number:text>"
                + "<number:day number:style=\"long\"/>"
                + "</number:date-style>"
                + "<number:boolean-style style:name=\"N101\"><number:boolean/></number:boolean-style>"
                + "<style:style style:name=\"" + OdsCodec.DATE_STYLE_NAME
                + "\" style:family=\"table-cell\" style:data-style-name=\"N100\"/>"
                + "<style:style style:name=\"" + OdsCodec.BOOL_STYLE_NAME
                + "\" style:family=\"table-cell\" style:data-style-name=\"N101\"/>"
                + "</office:automatic-styles>"
                + "<office:body><office:spreadsheet>";
        out.write(prefix.getBytes(StandardCharsets.UTF_8));
    }

    private void finishActiveSheet() throws IOException {
        if (activeSheet == null) {
            return;
        }
        SheetFile sheet = activeSheet;
        activeSheet = null;
        try {
            runXml(() -> {
                sheet.writer.writeEndElement();
                sheet.writer.flush();
                sheet.writer.close();
            });
        } finally {
            sheet.out.close();
        }
    }

    @Override
    public void close() throws IOException {
        try {
            finishActiveSheet();
        } finally {
            for (SheetFile sheet : sheets) {
                Files.deleteIfExists(sheet.path);
            }
            sheets.clear();
        }
    }

    private static final class SheetFile {
        private final Path path;
        private final OutputStream out;
        private final XMLStreamWriter writer;

        private SheetFile(Path path, OutputStream out, XMLStreamWriter writer) {
            this.path = path;
            this.out = out;
            this.writer = writer;
        }
    }
}
