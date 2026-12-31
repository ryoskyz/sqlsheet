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

/** Immutable representation of a single item in an SQL {@code ORDER BY} clause. */
public final class OrderByItem {

    /** Null placement mode for an {@code ORDER BY} item. */
    public enum NullOrdering {
        /** Follow SQL default ({@code NULLS LAST} for {@code ASC}, {@code NULLS FIRST} for {@code DESC}). */
        DEFAULT,
        /** Place {@code NULL} values before all non-null values. */
        NULLS_FIRST,
        /** Place {@code NULL} values after all non-null values. */
        NULLS_LAST
    }

    private final String column;
    private final int columnIndex;
    private final WherePredicate.ValueExpr expression;
    private final boolean ascending;
    private final NullOrdering nullOrdering;

    /** Creates an {@code ORDER BY} item referencing a column name. */
    public OrderByItem(String column, boolean ascending, NullOrdering nullOrdering) {
        this.column = column;
        this.columnIndex = 0;
        this.expression = null;
        this.ascending = ascending;
        this.nullOrdering = nullOrdering != null ? nullOrdering : NullOrdering.DEFAULT;
    }

    /** Creates an {@code ORDER BY} item referencing a 1-based ordinal column position. */
    public OrderByItem(int columnIndex, boolean ascending, NullOrdering nullOrdering) {
        this.column = null;
        this.columnIndex = columnIndex;
        this.expression = null;
        this.ascending = ascending;
        this.nullOrdering = nullOrdering != null ? nullOrdering : NullOrdering.DEFAULT;
    }

    /** Creates an {@code ORDER BY} item evaluated from a scalar expression. */
    public OrderByItem(
            WherePredicate.ValueExpr expression, boolean ascending, NullOrdering nullOrdering) {
        this.column = null;
        this.columnIndex = 0;
        this.expression = expression;
        this.ascending = ascending;
        this.nullOrdering = nullOrdering != null ? nullOrdering : NullOrdering.DEFAULT;
    }

    /** Returns the target column name, or {@code null} when addressed by ordinal index or expression. */
    public String getColumn() {
        return column;
    }

    /** Returns the 1-based ordinal column index, or {@code 0} when addressed by column name or expression. */
    public int getColumnIndex() {
        return columnIndex;
    }

    /** Returns the scalar sort expression, or {@code null} for plain column or ordinal items. */
    public WherePredicate.ValueExpr getExpression() {
        return expression;
    }

    /** Returns {@code true} for {@code ASC}, {@code false} for {@code DESC}. */
    public boolean isAscending() {
        return ascending;
    }

    /** Returns the requested null ordering policy. */
    public NullOrdering getNullOrdering() {
        return nullOrdering;
    }

    /** Returns {@code true} if {@code NULL} values should sort before non-null values. */
    public boolean isNullsFirst() {
        if (nullOrdering == NullOrdering.NULLS_FIRST) {
            return true;
        }
        if (nullOrdering == NullOrdering.NULLS_LAST) {
            return false;
        }
        return !ascending;
    }
}
