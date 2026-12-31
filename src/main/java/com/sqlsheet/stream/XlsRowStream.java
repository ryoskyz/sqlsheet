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
package com.sqlsheet.stream;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.URL;
import java.nio.file.Files;
import java.nio.file.Path;
import java.sql.Date;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Iterator;
import java.util.List;
import org.apache.poi.hssf.eventusermodel.HSSFEventFactory;
import org.apache.poi.hssf.eventusermodel.HSSFRequest;
import org.apache.poi.hssf.record.BoundSheetRecord;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;

/**
 * {@link StreamingRowSource} for legacy BIFF8 ({@code .xls}) files backed by the existing {@link XlsSheetIterator}.
 */
public final class XlsRowStream implements StreamingRowSource {

    private final Path tempFile;
    private final List<String> sheetNames;

    private XlsRowStream(Path tempFile, List<String> sheetNames) {
        this.tempFile = tempFile;
        this.sheetNames = Collections.unmodifiableList(sheetNames);
    }

    /** Spools an {@code .xls} stream to a temporary file and discovers worksheet names. */
    public static XlsRowStream open(InputStream inputStream) throws IOException {
        Path temp = Files.createTempFile("sqlsheet-xls-stream-", ".xls");
        try {
            try (OutputStream out = Files.newOutputStream(temp)) {
                inputStream.transferTo(out);
            }
            List<String> names = readSheetNames(temp);
            return new XlsRowStream(temp, names);
        } catch (IOException | RuntimeException e) {
            Files.deleteIfExists(temp);
            throw e;
        }
    }

    private static List<String> readSheetNames(Path file) throws IOException {
        List<String> names = new ArrayList<>();
        try (InputStream in = Files.newInputStream(file);
                POIFSFileSystem fs = new POIFSFileSystem(in)) {
            HSSFRequest req = new HSSFRequest();
            req.addListener(
                    record -> names.add(((BoundSheetRecord) record).getSheetname()),
                    BoundSheetRecord.sid);
            HSSFEventFactory factory = new HSSFEventFactory();
            factory.processWorkbookEvents(req, fs);
        }
        return names;
    }

    @Override
    public List<String> getSheetNames() {
        return sheetNames;
    }

    @Override
    public Iterator<Object[]> openSheet(String sheetName) throws SQLException, IOException {
        String matched = findSheetName(sheetNames, sheetName);
        URL url = tempFile.toUri().toURL();
        XlsSheetIterator it = new XlsSheetIterator(url, matched);
        return new Iterator<Object[]>() {
            private boolean headerEmitted;
            private boolean exhausted;
            private Object[] pending;

            private void advance() {
                if (!headerEmitted) {
                    headerEmitted = true;
                    List<AbstractXlsSheetIterator.CellValueHolder> cols = it.getColumns();
                    Object[] row = new Object[cols.size()];
                    for (int i = 0; i < cols.size(); i++) {
                        row[i] = cols.get(i).stringValue;
                    }
                    pending = row;
                    return;
                }
                if (exhausted || !it.hasNext()) {
                    exhausted = true;
                    closeQuietly(it);
                    pending = null;
                    return;
                }
                @SuppressWarnings("unchecked")
                List<AbstractXlsSheetIterator.CellValueHolder> vals =
                        (List<AbstractXlsSheetIterator.CellValueHolder>) it.next();
                Object[] row = new Object[vals.size()];
                for (int i = 0; i < vals.size(); i++) {
                    row[i] = toValue(vals.get(i));
                }
                pending = row;
            }

            @Override
            public boolean hasNext() {
                if (pending == null && !exhausted) {
                    advance();
                }
                return pending != null;
            }

            @Override
            public Object[] next() {
                Object[] out = hasNext() ? pending : null;
                pending = null;
                return out;
            }
        };
    }

    private static void closeQuietly(XlsSheetIterator it) {
        try {
            it.onClose();
        } catch (SQLException ignored) {
            // ignore close errors on exhausted iterator
        }
    }

    @SuppressWarnings("JavaUtilDate") // CellValueHolder exposes java.util.Date
    private static Object toValue(AbstractXlsSheetIterator.CellValueHolder holder) {
        if (holder.blank) {
            return null;
        }
        if (holder.dateValue != null) {
            return new Date(holder.dateValue.getTime());
        }
        if (holder.booleanValue != null) {
            return holder.booleanValue;
        }
        if (holder.doubleValue != null) {
            return holder.doubleValue;
        }
        return holder.stringValue;
    }

    /** Matches a sheet name case-insensitively against {@code names}. */
    public static String findSheetName(List<String> names, String target) throws SQLException {
        for (String name : names) {
            if (name.equalsIgnoreCase(target)) {
                return name;
            }
        }
        throw new SQLException("No sheet named '" + target + "' found.");
    }

    @Override
    public void close() throws IOException {
        Files.deleteIfExists(tempFile);
    }
}
