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

import java.sql.Date;
import java.sql.SQLException;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.Instant;
import java.time.LocalDate;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Set;
import java.util.function.Function;
import java.util.regex.Pattern;

/**
 * Immutable representation and evaluator of a SQL {@code WHERE} predicate independent of Apache POI.
 */
public final class WherePredicate {

    /** Comparison operators supported in simple {@code WHERE} predicates. */
    public enum Op {
        /** Equality ({@code =}). */
        EQ,
        /** Inequality ({@code !=} or {@code <>}). */
        NEQ,
        /** Less than ({@code <}). */
        LT,
        /** Less than or equal ({@code <=}). */
        LTE,
        /** Greater than ({@code >}). */
        GT,
        /** Greater than or equal ({@code >=}). */
        GTE
    }

    /** Function resolving a column name to a row value. */
    @FunctionalInterface
    public interface ColumnResolver {
        /** Returns the value for the given column name on the current row, or {@code null}. */
        Object getValue(String columnName);
    }

    /** Function evaluating a predicate against resolved row values and bound parameters. */
    @FunctionalInterface
    private interface Matcher {
        boolean test(ColumnResolver resolver, List<Object> params) throws SQLException;
    }

    private final Matcher matcher;
    private final Set<String> referencedColumns;

    private WherePredicate(Matcher matcher, Set<String> referencedColumns) {
        this.matcher = matcher;
        this.referencedColumns = Collections.unmodifiableSet(referencedColumns);
    }

    /** Returns the unmodifiable set of column names referenced by this predicate. */
    public Set<String> getReferencedColumns() {
        return referencedColumns;
    }

    /** Evaluates this predicate using the supplied row value resolver and bound parameters. */
    public boolean evaluate(ColumnResolver resolver, List<Object> params) throws SQLException {
        return matcher.test(resolver, params != null ? params : Collections.emptyList());
    }

    /** Combines two predicates with logical {@code AND}. */
    public static WherePredicate and(WherePredicate left, WherePredicate right) {
        Set<String> cols = union(left.referencedColumns, right.referencedColumns);
        return new WherePredicate(
                (r, p) -> left.evaluate(r, p) && right.evaluate(r, p), cols);
    }

    /** Combines two predicates with logical {@code OR}. */
    public static WherePredicate or(WherePredicate left, WherePredicate right) {
        Set<String> cols = union(left.referencedColumns, right.referencedColumns);
        return new WherePredicate(
                (r, p) -> left.evaluate(r, p) || right.evaluate(r, p), cols);
    }

    /** Negates a predicate with logical {@code NOT}. */
    public static WherePredicate not(WherePredicate inner) {
        return new WherePredicate((r, p) -> !inner.evaluate(r, p), inner.referencedColumns);
    }

    /** Creates an {@code IS NULL} or {@code IS NOT NULL} predicate. */
    public static WherePredicate isNull(String column, boolean negated) {
        return new WherePredicate(
                (r, p) -> {
                    boolean isNull = r.getValue(column) == null;
                    return negated ? !isNull : isNull;
                },
                Set.of(column));
    }

    /** Creates a binary comparison predicate against a literal or bound parameter. */
    public static WherePredicate comparison(
            String column, Op op, Object value, int paramIndex) {
        return new WherePredicate(
                (r, p) -> {
                    Object left = r.getValue(column);
                    Object right = resolveOperand(value, paramIndex, p);
                    if (left == null || right == null) {
                        return false;
                    }
                    int cmp = compareValues(left, right);
                    return matchesOp(cmp, op);
                },
                Set.of(column));
    }

    /** Creates a binary comparison predicate between two columns on the same row. */
    public static WherePredicate comparisonColumns(String leftColumn, Op op, String rightColumn) {
        return new WherePredicate(
                (r, p) -> {
                    Object left = r.getValue(leftColumn);
                    Object right = r.getValue(rightColumn);
                    if (left == null || right == null) {
                        return false;
                    }
                    return matchesOp(compareValues(left, right), op);
                },
                union(Set.of(leftColumn), Set.of(rightColumn)));
    }

    /** Creates a {@code BETWEEN} or {@code NOT BETWEEN} predicate (inclusive bounds). */
    public static WherePredicate between(
            String column,
            Object low,
            int lowParam,
            Object high,
            int highParam,
            boolean negated) {
        return new WherePredicate(
                (r, p) -> {
                    Object val = r.getValue(column);
                    Object lo = resolveOperand(low, lowParam, p);
                    Object hi = resolveOperand(high, highParam, p);
                    if (val == null || lo == null || hi == null) {
                        return false;
                    }
                    boolean inRange = compareValues(val, lo) >= 0 && compareValues(val, hi) <= 0;
                    return negated ? !inRange : inRange;
                },
                Set.of(column));
    }

    private static boolean matchesOp(int cmp, Op op) {
        switch (op) {
            case EQ:
                return cmp == 0;
            case NEQ:
                return cmp != 0;
            case LT:
                return cmp < 0;
            case LTE:
                return cmp <= 0;
            case GT:
                return cmp > 0;
            case GTE:
            default:
                return cmp >= 0;
        }
    }

    /** Creates a {@code LIKE} or {@code NOT LIKE} predicate using SQL {@code %} and {@code _} wildcards. */
    public static WherePredicate like(
            String column, Object patternVal, int paramIndex, boolean negated) {
        return like(column, patternVal, paramIndex, '\0', negated);
    }

    /** Creates a {@code LIKE} or {@code NOT LIKE} predicate with an optional escape character. */
    public static WherePredicate like(
            String column,
            Object patternVal,
            int paramIndex,
            char escapeChar,
            boolean negated) {
        return like(column, patternVal, paramIndex, escapeChar, negated, false);
    }

    /** Creates a {@code LIKE} / {@code ILIKE} predicate with optional escape and case folding. */
    public static WherePredicate like(
            String column,
            Object patternVal,
            int paramIndex,
            char escapeChar,
            boolean negated,
            boolean caseInsensitive) {
        return new WherePredicate(
                (r, p) -> {
                    Object left = r.getValue(column);
                    Object right = resolveOperand(patternVal, paramIndex, p);
                    if (left == null || right == null) {
                        return false;
                    }
                    boolean matched =
                            compileLikePattern(String.valueOf(right), escapeChar, caseInsensitive)
                                    .matcher(String.valueOf(left))
                                    .matches();
                    return negated ? !matched : matched;
                },
                Set.of(column));
    }

    /** Creates an {@code IN (...)} or {@code NOT IN (...)} predicate. */
    public static WherePredicate in(
            String column, List<Object> values, List<Integer> paramIndices, boolean negated) {
        List<Object> safeValues = new ArrayList<>(values);
        List<Integer> safeIndices = new ArrayList<>(paramIndices);
        return new WherePredicate(
                (r, p) -> {
                    Object left = r.getValue(column);
                    if (left == null) {
                        return false;
                    }
                    for (int i = 0; i < safeValues.size(); i++) {
                        Object candidate = resolveOperand(safeValues.get(i), safeIndices.get(i), p);
                        if (candidate != null && compareValues(left, candidate) == 0) {
                            return !negated;
                        }
                    }
                    return negated;
                },
                Set.of(column));
    }

    private static Set<String> union(Set<String> a, Set<String> b) {
        java.util.LinkedHashSet<String> merged = new java.util.LinkedHashSet<>(a);
        merged.addAll(b);
        return merged;
    }

    private static Object resolveOperand(Object literal, int paramIndex, List<Object> params)
            throws SQLException {
        if (paramIndex < 0) {
            return literal;
        }
        if (paramIndex >= params.size()) {
            throw new SQLException("Missing parameter at index " + (paramIndex + 1));
        }
        return params.get(paramIndex);
    }

    private static Pattern compileLikePattern(
            String sqlPattern, char escapeChar, boolean caseInsensitive) {
        StringBuilder regex = new StringBuilder("^");
        StringBuilder literal = new StringBuilder();
        Function<StringBuilder, Void> flush = buf -> {
            if (buf.length() > 0) {
                regex.append(Pattern.quote(buf.toString()));
                buf.setLength(0);
            }
            return null;
        };
        for (int i = 0; i < sqlPattern.length(); i++) {
            char ch = sqlPattern.charAt(i);
            if (escapeChar != '\0' && ch == escapeChar && i + 1 < sqlPattern.length()) {
                literal.append(sqlPattern.charAt(++i));
            } else if (ch == '%') {
                flush.apply(literal);
                regex.append(".*");
            } else if (ch == '_') {
                flush.apply(literal);
                regex.append('.');
            } else {
                literal.append(ch);
            }
        }
        flush.apply(literal);
        regex.append('$');
        int flags = caseInsensitive
                ? Pattern.DOTALL | Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE
                : Pattern.DOTALL;
        return Pattern.compile(regex.toString(), flags);
    }

    private static int compareValues(Object left, Object right) {
        if (left instanceof Number && right instanceof Number) {
            return Double.compare(
                    ((Number) left).doubleValue(), ((Number) right).doubleValue());
        }
        if (left instanceof Boolean && right instanceof Boolean) {
            return Boolean.compare((Boolean) left, (Boolean) right);
        }
        Long leftMillis = toEpochMillis(left);
        Long rightMillis = toEpochMillis(right);
        if (leftMillis != null && rightMillis != null) {
            return Long.compare(leftMillis, rightMillis);
        }
        return String.valueOf(left).compareTo(String.valueOf(right));
    }

    private static Long toEpochMillis(Object value) {
        if (value instanceof Long) {
            return (Long) value;
        }
        if (value instanceof Date) {
            return ((Date) value).toLocalDate()
                    .atStartOfDay(ZoneId.systemDefault())
                    .toInstant()
                    .toEpochMilli();
        }
        if (value instanceof Timestamp) {
            return ((Timestamp) value).toInstant().toEpochMilli();
        }
        if (value instanceof Time) {
            return ((Time) value).toLocalTime()
                    .atDate(LocalDate.of(1970, 1, 1))
                    .atZone(ZoneId.systemDefault())
                    .toInstant()
                    .toEpochMilli();
        }
        if (value instanceof String) {
            try {
                return LocalDate.parse((String) value)
                        .atStartOfDay(ZoneId.systemDefault())
                        .toInstant()
                        .toEpochMilli();
            } catch (RuntimeException ignored) {
                return null;
            }
        }
        if (value instanceof Instant) {
            return ((Instant) value).toEpochMilli();
        }
        return null;
    }
}
