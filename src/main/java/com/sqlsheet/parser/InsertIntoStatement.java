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
package com.sqlsheet.parser;

import java.util.Collections;
import java.util.List;

/**
 * Handle on a parsed SQL statement of the form INSERT INTO xxx (xxx) VALUE (xxx).
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public interface InsertIntoStatement extends ParsedStatement {

    /** Returns the target table name. */
    String getTable();

    /** Returns the column names listed in the INSERT statement. */
    List<String> getColumns();

    /** Returns the literal or parameter values to insert. */
    List<Object> getValues();

    /** Returns all row value lists (supports multi-row {@code INSERT VALUES (...), (...)}). */
    default List<List<Object>> getValueRows() {
        return Collections.singletonList(getValues());
    }

    /** Returns the source {@code SELECT} statement for {@code INSERT INTO ... SELECT}, or {@code null}. */
    default SelectStarStatement getSelectSource() {
        return null;
    }
}
