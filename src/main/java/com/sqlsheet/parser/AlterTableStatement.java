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
 * Parsed representation of an {@code ALTER TABLE} statement ({@code ADD}, {@code DROP}, {@code RENAME COLUMN}, or
 * {@code RENAME TO}).
 */
public interface AlterTableStatement extends ParsedStatement {

    /** Supported {@code ALTER TABLE} operations. */
    enum Operation {
        /** {@code ALTER TABLE ... ADD [COLUMN]}. */
        ADD,
        /** {@code ALTER TABLE ... DROP [COLUMN] [IF EXISTS]}. */
        DROP,
        /** {@code ALTER TABLE ... RENAME COLUMN <old> TO <new>}. */
        RENAME_COLUMN,
        /** {@code ALTER TABLE ... RENAME TO <new>}. */
        RENAME_TABLE
    }

    /** Returns the target table (sheet) name. */
    String getTable();

    /** Returns the names of the columns to add or drop in order. */
    List<String> getColumns();

    /**
     * Returns the declared SQL data types aligned with {@link #getColumns()} (empty for {@code DROP}/{@code RENAME}).
     */
    List<String> getTypes();

    /** Returns {@code true} if {@code IF EXISTS} was specified on the table name. */
    boolean isIfExists();

    /** Returns the {@code ALTER TABLE} operation type. */
    default Operation getOperation() {
        return Operation.ADD;
    }

    /** Returns {@code true} if {@code IF EXISTS} was specified on the target column for {@code DROP COLUMN}. */
    default boolean isColumnIfExists() {
        return false;
    }

    /** Returns {@code true} if {@code IF EXISTS} was specified for the column at {@code index} in {@code DROP}. */
    default boolean isColumnIfExists(int index) {
        return index == 0 && isColumnIfExists();
    }

    /**
     * Returns {@code true} if {@code IF NOT EXISTS} was specified for the column at {@code index} in {@code ADD}.
     */
    default boolean isColumnIfNotExists(int index) {
        return false;
    }

    /** Returns the original column name for {@code RENAME COLUMN}, or {@code null}. */
    default String getOldColumn() {
        return null;
    }

    /** Returns the new column name for {@code RENAME COLUMN}, or {@code null}. */
    default String getNewColumn() {
        return null;
    }

    /** Returns the new table (sheet) name for {@code RENAME TO}, or {@code null}. */
    default String getNewTable() {
        return null;
    }
}
