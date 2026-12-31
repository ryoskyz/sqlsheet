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

/** Immutable representation of a single SQL aggregate projection without {@code GROUP BY}. */
public final class AggregateItem {

    /** Supported aggregate function types. */
    public enum FunctionType {
        /** Row or non-null expression count ({@code COUNT}). */
        COUNT,
        /** Numeric sum ({@code SUM}). */
        SUM,
        /** Numeric arithmetic mean ({@code AVG}). */
        AVG,
        /** Minimum comparable non-null value ({@code MIN}). */
        MIN,
        /** Maximum comparable non-null value ({@code MAX}). */
        MAX,
        /** Concatenated non-null values ({@code STRING_AGG} / {@code GROUP_CONCAT}). */
        STRING_AGG
    }

    private final FunctionType type;
    private final WherePredicate.ValueExpr expr;
    private final WherePredicate.ValueExpr separatorExpr;
    private final boolean distinct;
    private final String label;

    /** Creates an aggregate item definition. */
    public AggregateItem(
            FunctionType type, WherePredicate.ValueExpr expr, boolean distinct, String label) {
        this(type, expr, null, distinct, label);
    }

    /** Creates an aggregate item definition with an optional separator expression. */
    public AggregateItem(
            FunctionType type,
            WherePredicate.ValueExpr expr,
            WherePredicate.ValueExpr separatorExpr,
            boolean distinct,
            String label) {
        this.type = type;
        this.expr = expr;
        this.separatorExpr = separatorExpr;
        this.distinct = distinct;
        this.label = label;
    }

    /** Returns the separator expression for {@code STRING_AGG}/{@code GROUP_CONCAT}, or {@code null}. */
    public WherePredicate.ValueExpr getSeparatorExpr() {
        return separatorExpr;
    }

    /** Returns the aggregate function type. */
    public FunctionType getType() {
        return type;
    }

    /** Returns the target expression, or {@code null} for {@code COUNT(*)}. */
    public WherePredicate.ValueExpr getExpr() {
        return expr;
    }

    /** Returns {@code true} when {@code DISTINCT} was specified (supported for {@code COUNT}). */
    public boolean isDistinct() {
        return distinct;
    }

    /** Returns the output column label (alias if specified, otherwise the expression text). */
    public String getLabel() {
        return label;
    }
}
