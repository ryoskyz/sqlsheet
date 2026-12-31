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

import java.io.Closeable;
import java.io.IOException;
import java.sql.SQLException;
import java.util.Iterator;
import java.util.List;

/** Format-independent, forward-only row streaming source for {@code readStreaming=true}. */
public interface StreamingRowSource extends Closeable {

    /** Returns the ordered worksheet names contained in this source. */
    List<String> getSheetNames();

    /** Opens a forward-only row iterator for the named worksheet (case-insensitive match). */
    Iterator<Object[]> openSheet(String sheetName) throws SQLException, IOException;

    @Override
    void close() throws IOException;
}
