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

/** Parsed representation of {@code SHOW TABLES} or {@code DESCRIBE table_name} / {@code DESC table_name}. */
public interface MetadataQueryStatement extends ParsedStatement {

    /** Supported metadata query kinds. */
    enum Kind {
        /** {@code SHOW TABLES}. */
        SHOW_TABLES,
        /** {@code DESCRIBE table_name} or {@code DESC table_name}. */
        DESCRIBE
    }

    /** Returns the metadata query kind. */
    Kind getKind();

    /** Returns the target table name for {@link Kind#DESCRIBE}, or {@code null} for {@link Kind#SHOW_TABLES}. */
    default String getTable() {
        return null;
    }
}
