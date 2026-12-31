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
package com.sqlsheet.parser;

import java.util.List;

/**
 * Handle on a parsed SQL {@code UPDATE 
 * 
<table>
 *  SET ... [WHERE ...]} statement.
 */
public interface UpdateStatement extends ParsedStatement {

    /** Returns the target table name to update. */
    String getTable();

    /** Returns the target column names listed in the {@code SET} clause. */
    List<String> getColumns();

    /** Returns the parsed values aligned with {@link #getColumns()}. */
    List<Object> getValues();

    /** Returns 0-based parameter indices aligned with {@link #getColumns()} ({@code -1} for literals). */
    List<Integer> getValueParamIndices();

    /** Returns the parsed {@code WHERE} predicate, or {@code null} when updating all rows. */
    WherePredicate getWhere();
}
