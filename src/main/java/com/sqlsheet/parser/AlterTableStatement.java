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
 * Parsed representation of an {@code ALTER TABLE ... ADD [COLUMN]} statement.
 */
public interface AlterTableStatement extends ParsedStatement {

    /** Returns the target table (sheet) name. */
    String getTable();

    /** Returns the names of the columns to add in order. */
    List<String> getColumns();

    /** Returns the declared SQL data types aligned with {@link #getColumns()}. */
    List<String> getTypes();

    /** Returns {@code true} if {@code IF EXISTS} was specified on the table name. */
    boolean isIfExists();
}
