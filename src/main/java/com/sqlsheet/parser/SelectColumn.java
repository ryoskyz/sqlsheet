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

/** Immutable representation of a projected {@code SELECT} column or expression and optional alias. */
public final class SelectColumn {

    private final String columnName;
    private final String label;
    private final WherePredicate.ValueExpr expression;

    /** Creates a projected column specification with an optional display alias. */
    public SelectColumn(String columnName, String alias) {
        this(columnName, alias, null);
    }

    /** Creates a projected column or expression specification with an optional display alias. */
    public SelectColumn(String columnName, String alias, WherePredicate.ValueExpr expression) {
        this.columnName = columnName;
        this.label = alias != null && !alias.isEmpty() ? alias : columnName;
        this.expression = expression;
    }

    /** Returns the source column name in the underlying worksheet, or {@code null} for expressions. */
    public String getColumnName() {
        return columnName;
    }

    /** Returns the projected column label (the alias if specified, otherwise the column name or expression). */
    public String getLabel() {
        return label;
    }

    /** Returns the scalar value expression, or {@code null} for a plain column reference. */
    public WherePredicate.ValueExpr getExpression() {
        return expression;
    }
}
