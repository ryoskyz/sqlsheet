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

import java.math.BigDecimal;
import java.math.MathContext;
import java.math.RoundingMode;
import java.sql.Date;
import java.sql.SQLException;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.time.temporal.ChronoUnit;
import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.function.Function;
import java.util.function.UnaryOperator;
import java.util.regex.Pattern;
import java.util.regex.PatternSyntaxException;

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

    /** Whitespace trimming direction for {@code TRIM}. */
    public enum TrimMode {
        /** Trim both leading and trailing whitespace. */
        BOTH,
        /** Trim leading whitespace only. */
        LEADING,
        /** Trim trailing whitespace only. */
        TRAILING
    }

    /** Binary arithmetic operators supported in value expressions. */
    public enum ArithOp {
        /** Addition ({@code +}). */
        ADD,
        /** Subtraction ({@code -}). */
        SUB,
        /** Multiplication ({@code *}). */
        MUL,
        /** Division ({@code /}). */
        DIV,
        /** Modulo ({@code %}). */
        MOD
    }

    /** Function resolving a column name to a row value. */
    @FunctionalInterface
    public interface ColumnResolver {
        /** Returns the value for the given column name on the current row, or {@code null}. */
        Object getValue(String columnName);
    }

    /** Function evaluating a value expression against row values and bound parameters. */
    @FunctionalInterface
    private interface ValueEvaluator {
        Object eval(ColumnResolver resolver, List<Object> params) throws SQLException;
    }

    /** Immutable value expression usable inside {@code WHERE} predicates. */
    public static final class ValueExpr {
        private static final int MAX_REPEAT_LENGTH = 1_048_576;
        private final ValueEvaluator evaluator;
        private final Set<String> referencedColumns;

        private ValueExpr(ValueEvaluator evaluator, Set<String> referencedColumns) {
            this.evaluator = evaluator;
            this.referencedColumns = Collections.unmodifiableSet(referencedColumns);
        }

        /** Evaluates this expression for the current row and bound parameters. */
        public Object evaluate(ColumnResolver resolver, List<Object> params) throws SQLException {
            return evaluator.eval(resolver, params);
        }

        /** Returns the unmodifiable set of columns referenced by this expression. */
        public Set<String> getReferencedColumns() {
            return referencedColumns;
        }

        /** Creates a column reference expression. */
        public static ValueExpr column(String column) {
            return new ValueExpr((r, p) -> r.getValue(column), Set.of(column));
        }

        /** Creates a literal or bound-parameter expression. */
        public static ValueExpr operand(Object literal, int paramIndex) {
            return new ValueExpr(
                    (r, p) -> resolveOperand(literal, paramIndex, p), Collections.emptySet());
        }

        /** Wraps an expression with {@code UPPER(...)}. */
        public static ValueExpr upper(ValueExpr inner) {
            return transform(inner, s -> s.toUpperCase(Locale.ROOT));
        }

        /** Wraps an expression with {@code LOWER(...)}. */
        public static ValueExpr lower(ValueExpr inner) {
            return transform(inner, s -> s.toLowerCase(Locale.ROOT));
        }

        /** Wraps an expression with {@code LENGTH(...)}, returning a {@link Long} character count. */
        public static ValueExpr length(ValueExpr inner) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        return val == null ? null : (long) String.valueOf(val).length();
                    },
                    inner.referencedColumns);
        }

        /** Wraps an expression with {@code TRIM(...)} using the given mode. */
        public static ValueExpr trim(ValueExpr inner, TrimMode mode) {
            UnaryOperator<String> fn;
            switch (mode) {
                case LEADING:
                    fn = String::stripLeading;
                    break;
                case TRAILING:
                    fn = String::stripTrailing;
                    break;
                case BOTH:
                default:
                    fn = String::strip;
                    break;
            }
            return transform(inner, fn);
        }

        /** Wraps an expression with {@code TRIM(mode chars FROM inner)} removing matching characters. */
        public static ValueExpr trimChars(ValueExpr inner, ValueExpr charsExpr, TrimMode mode) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        Object charsVal = charsExpr.evaluate(r, p);
                        if (val == null || charsVal == null) {
                            return null;
                        }
                        return stripCustomChars(
                                String.valueOf(val), String.valueOf(charsVal), mode);
                    },
                    union(inner.referencedColumns, charsExpr.referencedColumns));
        }

        private static String stripCustomChars(String text, String chars, TrimMode mode) {
            int start = 0;
            int end = text.length();
            if (mode == TrimMode.BOTH || mode == TrimMode.LEADING) {
                while (start < end && chars.indexOf(text.charAt(start)) >= 0) {
                    start++;
                }
            }
            if (mode == TrimMode.BOTH || mode == TrimMode.TRAILING) {
                while (end > start && chars.indexOf(text.charAt(end - 1)) >= 0) {
                    end--;
                }
            }
            return text.substring(start, end);
        }

        private static Set<String> collectReferencedColumns(List<ValueExpr> args) {
            Set<String> cols = new LinkedHashSet<>();
            for (ValueExpr arg : args) {
                cols.addAll(arg.referencedColumns);
            }
            return cols;
        }

        /** Returns the first non-{@code null} evaluated value across {@code args}. */
        public static ValueExpr coalesce(List<ValueExpr> args) {
            List<ValueExpr> copy = List.copyOf(args);
            return new ValueExpr(
                    (r, p) -> {
                        for (ValueExpr arg : copy) {
                            Object val = arg.evaluate(r, p);
                            if (val != null) {
                                return val;
                            }
                        }
                        return null;
                    },
                    collectReferencedColumns(copy));
        }

        /** Returns {@code null} if {@code left} equals {@code right}, otherwise returns {@code left}. */
        public static ValueExpr nullIf(ValueExpr left, ValueExpr right) {
            return new ValueExpr(
                    (r, p) -> {
                        Object l = left.evaluate(r, p);
                        Object rv = right.evaluate(r, p);
                        if (l == null || rv == null) {
                            return l;
                        }
                        return compareValues(l, rv) == 0 ? null : l;
                    },
                    union(left.referencedColumns, right.referencedColumns));
        }

        /** Concatenates evaluated string representations, skipping {@code null} arguments. */
        public static ValueExpr concat(List<ValueExpr> args) {
            List<ValueExpr> copy = List.copyOf(args);
            return new ValueExpr(
                    (r, p) -> {
                        StringBuilder sb = new StringBuilder();
                        for (ValueExpr arg : copy) {
                            Object val = arg.evaluate(r, p);
                            if (val != null) {
                                sb.append(val);
                            }
                        }
                        return sb.toString();
                    },
                    collectReferencedColumns(copy));
        }

        /**
         * Replaces all literal occurrences of {@code from} with {@code to}; returns {@code null} if any arg is null.
         */
        public static ValueExpr replace(ValueExpr textExpr, ValueExpr fromExpr, ValueExpr toExpr) {
            Set<String> cols = union(
                    textExpr.referencedColumns,
                    union(fromExpr.referencedColumns, toExpr.referencedColumns));
            return new ValueExpr(
                    (r, p) -> {
                        Object t = textExpr.evaluate(r, p);
                        Object f = fromExpr.evaluate(r, p);
                        Object rep = toExpr.evaluate(r, p);
                        if (t == null || f == null || rep == null) {
                            return null;
                        }
                        return String.valueOf(t).replace(String.valueOf(f), String.valueOf(rep));
                    },
                    cols);
        }

        /** Evaluates a searched {@code CASE WHEN ... THEN ... [ELSE ...] END} expression. */
        public static ValueExpr searchedCase(
                List<WherePredicate> conditions, List<ValueExpr> results, ValueExpr elseExpr) {
            Set<String> cols = new LinkedHashSet<>();
            for (int i = 0; i < conditions.size(); i++) {
                cols.addAll(conditions.get(i).referencedColumns);
                cols.addAll(results.get(i).referencedColumns);
            }
            if (elseExpr != null) {
                cols.addAll(elseExpr.referencedColumns);
            }
            List<WherePredicate> condCopy = List.copyOf(conditions);
            List<ValueExpr> resCopy = List.copyOf(results);
            return new ValueExpr(
                    (r, p) -> {
                        for (int i = 0; i < condCopy.size(); i++) {
                            if (condCopy.get(i).evaluate(r, p)) {
                                return resCopy.get(i).evaluate(r, p);
                            }
                        }
                        return elseExpr != null ? elseExpr.evaluate(r, p) : null;
                    },
                    cols);
        }

        /** Extracts a 1-based SQL {@code SUBSTRING(text, start[, length])}. */
        public static ValueExpr substring(ValueExpr textExpr, ValueExpr startExpr, ValueExpr lenExpr) {
            Set<String> cols = union(textExpr.referencedColumns, startExpr.referencedColumns);
            if (lenExpr != null) {
                cols = union(cols, lenExpr.referencedColumns);
            }
            return new ValueExpr(
                    (r, p) -> evalSubstring(
                            textExpr.evaluate(r, p),
                            startExpr.evaluate(r, p),
                            lenExpr != null ? lenExpr.evaluate(r, p) : null,
                            lenExpr != null),
                    cols);
        }

        private static String evalSubstring(
                Object textVal, Object startVal, Object lenVal, boolean hasLen)
                throws SQLException {
            boolean missingLen = hasLen && lenVal == null;
            if (textVal == null || startVal == null || missingLen) {
                return null;
            }
            String text = String.valueOf(textVal);
            int start0 = toIntArg(startVal, "SUBSTRING start") - 1;
            int from = Math.max(start0, 0);
            int to = text.length();
            if (hasLen) {
                int len = toIntArg(lenVal, "SUBSTRING length");
                if (len < 0) {
                    throw new SQLException("SUBSTRING length must be non-negative: " + len);
                }
                to = (int) Math.min(Math.max((long) start0 + len, 0L), text.length());
            }
            return from >= to ? "" : text.substring(from, to);
        }

        private static int toIntArg(Object val, String label) throws SQLException {
            if (val instanceof Number) {
                return ((Number) val).intValue();
            }
            throw new SQLException(label + " must be numeric: " + val);
        }

        private static boolean isIntegral(Object val) {
            return val instanceof Byte
                    || val instanceof Short
                    || val instanceof Integer
                    || val instanceof Long;
        }

        private static BigDecimal toBigDecimal(Object val, String label) throws SQLException {
            if (val instanceof BigDecimal) {
                return (BigDecimal) val;
            }
            if (isIntegral(val)) {
                return BigDecimal.valueOf(((Number) val).longValue());
            }
            if (val instanceof Number) {
                return BigDecimal.valueOf(((Number) val).doubleValue());
            }
            throw new SQLException(label + " must be numeric: " + val);
        }

        private static Number toNumber(BigDecimal result, boolean preferIntegral) {
            if (preferIntegral) {
                try {
                    return result.longValueExact();
                } catch (ArithmeticException ignored) {
                    return result.doubleValue();
                }
            }
            return result.doubleValue();
        }

        /** Evaluates a binary arithmetic expression ({@code +}, {@code -}, {@code *}, {@code /}, {@code %}). */
        public static ValueExpr arithmetic(ValueExpr left, ArithOp op, ValueExpr right) {
            return new ValueExpr(
                    (r, p) -> evalArithmetic(left.evaluate(r, p), op, right.evaluate(r, p)),
                    union(left.referencedColumns, right.referencedColumns));
        }

        private static Number evalArithmetic(Object lVal, ArithOp op, Object rVal)
                throws SQLException {
            if (lVal == null || rVal == null) {
                return null;
            }
            BigDecimal l = toBigDecimal(lVal, "Arithmetic operand");
            BigDecimal r = toBigDecimal(rVal, "Arithmetic operand");
            boolean bothIntegral = isIntegral(lVal) && isIntegral(rVal);
            switch (op) {
                case ADD:
                    return toNumber(l.add(r), bothIntegral);
                case SUB:
                    return toNumber(l.subtract(r), bothIntegral);
                case MUL:
                    return toNumber(l.multiply(r), bothIntegral);
                case DIV:
                    if (r.compareTo(BigDecimal.ZERO) == 0) {
                        throw new SQLException("Division by zero.");
                    }
                    return l.divide(r, MathContext.DECIMAL128).doubleValue();
                case MOD:
                default:
                    if (r.compareTo(BigDecimal.ZERO) == 0) {
                        throw new SQLException("Modulo by zero.");
                    }
                    return toNumber(l.remainder(r, MathContext.DECIMAL128), bothIntegral);
            }
        }

        /** Evaluates unary negation ({@code -expr}). */
        public static ValueExpr negate(ValueExpr inner) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        BigDecimal bd = toBigDecimal(val, "Unary minus").negate();
                        return toNumber(bd, isIntegral(val));
                    },
                    inner.referencedColumns);
        }

        /** Evaluates {@code ABS(expr)}. */
        public static ValueExpr abs(ValueExpr inner) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        return toNumber(toBigDecimal(val, "ABS").abs(), isIntegral(val));
                    },
                    inner.referencedColumns);
        }

        /** Evaluates {@code ROUND(expr[, scale])} using {@link RoundingMode#HALF_UP}. */
        public static ValueExpr round(ValueExpr valueExpr, ValueExpr scaleExpr) {
            Set<String> cols = scaleExpr != null
                    ? union(valueExpr.referencedColumns, scaleExpr.referencedColumns)
                    : valueExpr.referencedColumns;
            return new ValueExpr(
                    (r, p) -> {
                        Object val = valueExpr.evaluate(r, p);
                        Object scaleVal = scaleExpr != null ? scaleExpr.evaluate(r, p) : null;
                        boolean missingScale = scaleExpr != null && scaleVal == null;
                        if (val == null || missingScale) {
                            return null;
                        }
                        int scale = scaleExpr != null ? toIntArg(scaleVal, "ROUND scale") : 0;
                        BigDecimal rounded =
                                toBigDecimal(val, "ROUND").setScale(scale, RoundingMode.HALF_UP);
                        boolean preferInt = scaleExpr == null && isIntegral(val);
                        return toNumber(rounded, preferInt);
                    },
                    cols);
        }

        /** Evaluates {@code CEIL(expr)} / {@code CEILING(expr)}. */
        public static ValueExpr ceil(ValueExpr inner) {
            return roundToIntMode(inner, "CEIL", RoundingMode.CEILING);
        }

        /** Evaluates {@code FLOOR(expr)}. */
        public static ValueExpr floor(ValueExpr inner) {
            return roundToIntMode(inner, "FLOOR", RoundingMode.FLOOR);
        }

        private static ValueExpr roundToIntMode(ValueExpr inner, String label, RoundingMode mode) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        return toBigDecimal(val, label).setScale(0, mode).doubleValue();
                    },
                    inner.referencedColumns);
        }

        /** Evaluates {@code CONCAT_WS(separator, arg1, ...)}, returning {@code null} if separator is null. */
        public static ValueExpr concatWs(ValueExpr sepExpr, List<ValueExpr> args) {
            List<ValueExpr> copy = List.copyOf(args);
            Set<String> cols = union(sepExpr.referencedColumns, collectReferencedColumns(copy));
            return new ValueExpr(
                    (r, p) -> {
                        Object sepVal = sepExpr.evaluate(r, p);
                        if (sepVal == null) {
                            return null;
                        }
                        String sep = String.valueOf(sepVal);
                        StringBuilder sb = new StringBuilder();
                        boolean first = true;
                        for (ValueExpr arg : copy) {
                            Object val = arg.evaluate(r, p);
                            if (val != null) {
                                if (!first) {
                                    sb.append(sep);
                                }
                                sb.append(val);
                                first = false;
                            }
                        }
                        return sb.toString();
                    },
                    cols);
        }

        /** Evaluates {@code LEFT(text, len)} or {@code RIGHT(text, len)}. */
        public static ValueExpr sliceEdge(
                ValueExpr textExpr, ValueExpr lenExpr, boolean fromRight) {
            String label = fromRight ? "RIGHT length" : "LEFT length";
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object lenVal = lenExpr.evaluate(r, p);
                        if (textVal == null || lenVal == null) {
                            return null;
                        }
                        int len = toIntArg(lenVal, label);
                        if (len < 0) {
                            throw new SQLException(label + " must be non-negative: " + len);
                        }
                        String text = String.valueOf(textVal);
                        int clamped = Math.min(len, text.length());
                        return fromRight
                                ? text.substring(text.length() - clamped)
                                : text.substring(0, clamped);
                    },
                    union(textExpr.referencedColumns, lenExpr.referencedColumns));
        }

        private static ValueExpr transform(ValueExpr inner, UnaryOperator<String> fn) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        return val == null ? null : fn.apply(String.valueOf(val));
                    },
                    inner.referencedColumns);
        }

        /** Extracts a date field ({@code YEAR}, {@code MONTH}, or {@code DAY}) as {@link Long}. */
        public static ValueExpr datePart(ValueExpr inner, String part) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        LocalDate date = toLocalDate(val, part);
                        if ("YEAR".equals(part)) {
                            return (long) date.getYear();
                        }
                        if ("MONTH".equals(part)) {
                            return (long) date.getMonthValue();
                        }
                        return (long) date.getDayOfMonth();
                    },
                    inner.referencedColumns);
        }

        private static LocalDate toLocalDate(Object val, String label) throws SQLException {
            if (val instanceof Date) {
                return ((Date) val).toLocalDate();
            }
            if (val instanceof Timestamp) {
                return ((Timestamp) val).toLocalDateTime().toLocalDate();
            }
            if (val instanceof java.util.Date) {
                return ((java.util.Date) val)
                        .toInstant()
                        .atZone(ZoneId.systemDefault())
                        .toLocalDate();
            }
            if (val instanceof String) {
                String text = ((String) val).trim();
                try {
                    if (text.indexOf(' ') >= 0 || text.indexOf('T') >= 0) {
                        return LocalDateTime.parse(text.replace(' ', 'T')).toLocalDate();
                    }
                    return LocalDate.parse(text);
                } catch (RuntimeException e) {
                    throw new SQLException(label + " requires a valid date value: " + val, e);
                }
            }
            throw new SQLException(label + " requires a valid date value: " + val);
        }

        /** Evaluates {@code GREATEST(...)} ({@code findMax = true}) or {@code LEAST(...)} ignoring {@code null}. */
        public static ValueExpr extreme(List<ValueExpr> args, boolean findMax) {
            List<ValueExpr> copy = List.copyOf(args);
            return new ValueExpr(
                    (r, p) -> {
                        Object best = null;
                        for (ValueExpr arg : copy) {
                            Object val = arg.evaluate(r, p);
                            if (val == null) {
                                continue;
                            }
                            if (best == null) {
                                best = val;
                            } else {
                                int cmp = compareValues(val, best);
                                if (findMax ? cmp > 0 : cmp < 0) {
                                    best = val;
                                }
                            }
                        }
                        return best;
                    },
                    collectReferencedColumns(copy));
        }

        /** Evaluates {@code POWER(base, exponent)}. */
        public static ValueExpr power(ValueExpr baseExpr, ValueExpr expExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object baseVal = baseExpr.evaluate(r, p);
                        Object expVal = expExpr.evaluate(r, p);
                        if (baseVal == null || expVal == null) {
                            return null;
                        }
                        double base = toBigDecimal(baseVal, "POWER").doubleValue();
                        double exp = toBigDecimal(expVal, "POWER").doubleValue();
                        return Math.pow(base, exp);
                    },
                    union(baseExpr.referencedColumns, expExpr.referencedColumns));
        }

        /** Evaluates {@code SQRT(expr)}, throwing {@link SQLException} on negative inputs. */
        public static ValueExpr sqrt(ValueExpr inner) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        double num = toBigDecimal(val, "SQRT").doubleValue();
                        if (num < 0d) {
                            throw new SQLException("SQRT argument must not be negative: " + num);
                        }
                        return Math.sqrt(num);
                    },
                    inner.referencedColumns);
        }

        /** Evaluates {@code SIGN(expr)}, returning {@code -1L}, {@code 0L}, or {@code 1L}. */
        public static ValueExpr sign(ValueExpr inner) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = inner.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        return (long) toBigDecimal(val, "SIGN").signum();
                    },
                    inner.referencedColumns);
        }

        /** Evaluates {@code REVERSE(expr)}. */
        public static ValueExpr reverse(ValueExpr inner) {
            return transform(inner, s -> new StringBuilder(s).reverse().toString());
        }

        /** Evaluates {@code REPEAT(text, count)} with a safe maximum output length. */
        public static ValueExpr repeat(ValueExpr textExpr, ValueExpr countExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object countVal = countExpr.evaluate(r, p);
                        if (textVal == null || countVal == null) {
                            return null;
                        }
                        int count = toIntArg(countVal, "REPEAT count");
                        if (count < 0) {
                            throw new SQLException("REPEAT count must be non-negative: " + count);
                        }
                        String text = String.valueOf(textVal);
                        long totalLen = (long) text.length() * count;
                        if (totalLen > MAX_REPEAT_LENGTH) {
                            throw new SQLException(
                                    "REPEAT output exceeds maximum length: " + totalLen);
                        }
                        return text.repeat(count);
                    },
                    union(textExpr.referencedColumns, countExpr.referencedColumns));
        }

        /** Evaluates {@code LPAD(text, len[, pad])} or {@code RPAD(text, len[, pad])}. */
        public static ValueExpr pad(
                ValueExpr textExpr, ValueExpr lenExpr, ValueExpr padExpr, boolean leftPad) {
            Set<String> cols = union(textExpr.referencedColumns, lenExpr.referencedColumns);
            if (padExpr != null) {
                cols = union(cols, padExpr.referencedColumns);
            }
            String label = leftPad ? "LPAD length" : "RPAD length";
            return new ValueExpr(
                    (r, p) -> evalPad(
                            textExpr.evaluate(r, p),
                            lenExpr.evaluate(r, p),
                            padExpr != null ? padExpr.evaluate(r, p) : " ",
                            padExpr != null,
                            leftPad,
                            label),
                    cols);
        }

        private static String evalPad(
                Object textVal,
                Object lenVal,
                Object padVal,
                boolean hasPad,
                boolean leftPad,
                String label)
                throws SQLException {
            boolean missingPad = hasPad && padVal == null;
            if (textVal == null || lenVal == null || missingPad) {
                return null;
            }
            int targetLen = toIntArg(lenVal, label);
            if (targetLen < 0) {
                throw new SQLException(label + " must be non-negative: " + targetLen);
            }
            if (targetLen > MAX_REPEAT_LENGTH) {
                throw new SQLException(label + " exceeds maximum length: " + targetLen);
            }
            String text = String.valueOf(textVal);
            if (text.length() >= targetLen) {
                return text.substring(0, targetLen);
            }
            String padStr = String.valueOf(padVal);
            if (padStr.isEmpty()) {
                return text;
            }
            int needed = targetLen - text.length();
            StringBuilder padding = new StringBuilder(needed);
            while (padding.length() < needed) {
                padding.append(padStr);
            }
            padding.setLength(needed);
            return leftPad ? padding.toString() + text : text + padding;
        }

        /** Evaluates 1-based {@code INSTR(text, needle)} / {@code LOCATE(needle, text)}. */
        public static ValueExpr instr(ValueExpr textExpr, ValueExpr needleExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object needleVal = needleExpr.evaluate(r, p);
                        if (textVal == null || needleVal == null) {
                            return null;
                        }
                        int idx = String.valueOf(textVal).indexOf(String.valueOf(needleVal));
                        return idx < 0 ? 0L : (long) (idx + 1);
                    },
                    union(textExpr.referencedColumns, needleExpr.referencedColumns));
        }

        /** Evaluates {@code DATEDIFF(endDate, startDate)} returning whole-day difference as {@link Long}. */
        public static ValueExpr dateDiff(ValueExpr endExpr, ValueExpr startExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object endVal = endExpr.evaluate(r, p);
                        Object startVal = startExpr.evaluate(r, p);
                        if (endVal == null || startVal == null) {
                            return null;
                        }
                        LocalDate endDate = toLocalDate(endVal, "DATEDIFF");
                        LocalDate startDate = toLocalDate(startVal, "DATEDIFF");
                        return ChronoUnit.DAYS.between(startDate, endDate);
                    },
                    union(endExpr.referencedColumns, startExpr.referencedColumns));
        }

        /** Evaluates {@code DATE_ADD(date, days)} ({@code subtract = false}) or {@code DATE_SUB(date, days)}. */
        public static ValueExpr dateAdd(ValueExpr dateExpr, ValueExpr daysExpr, boolean subtract) {
            String label = subtract ? "DATE_SUB" : "DATE_ADD";
            return new ValueExpr(
                    (r, p) -> {
                        Object dateVal = dateExpr.evaluate(r, p);
                        Object daysVal = daysExpr.evaluate(r, p);
                        if (dateVal == null || daysVal == null) {
                            return null;
                        }
                        LocalDate base = toLocalDate(dateVal, label);
                        long days = toLongArg(daysVal, label + " days");
                        return Date.valueOf(subtract ? base.minusDays(days) : base.plusDays(days));
                    },
                    union(dateExpr.referencedColumns, daysExpr.referencedColumns));
        }

        /** Evaluates {@code DATE_FORMAT(date, pattern)} using {@link DateTimeFormatter}. */
        public static ValueExpr dateFormat(ValueExpr dateExpr, ValueExpr patternExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object dateVal = dateExpr.evaluate(r, p);
                        Object patternVal = patternExpr.evaluate(r, p);
                        if (dateVal == null || patternVal == null) {
                            return null;
                        }
                        LocalDate date = toLocalDate(dateVal, "DATE_FORMAT");
                        String pattern = patternVal.toString();
                        try {
                            return date.format(DateTimeFormatter.ofPattern(pattern, Locale.ROOT));
                        } catch (IllegalArgumentException e) {
                            throw new SQLException("Invalid DATE_FORMAT pattern: " + pattern, e);
                        }
                    },
                    union(dateExpr.referencedColumns, patternExpr.referencedColumns));
        }

        /** Evaluates {@code SPLIT_PART(str, delim, part)} using 1-based indexing. */
        public static ValueExpr splitPart(
                ValueExpr textExpr, ValueExpr delimExpr, ValueExpr partExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object delimVal = delimExpr.evaluate(r, p);
                        Object partVal = partExpr.evaluate(r, p);
                        if (textVal == null || delimVal == null || partVal == null) {
                            return null;
                        }
                        int index = (int) toLongArg(partVal, "SPLIT_PART index");
                        if (index < 1) {
                            throw new SQLException("SPLIT_PART index must be >= 1: " + index);
                        }
                        String delim = delimVal.toString();
                        String[] parts = textVal.toString().split(Pattern.quote(delim), -1);
                        return index <= parts.length ? parts[index - 1] : "";
                    },
                    union(
                            union(textExpr.referencedColumns, delimExpr.referencedColumns),
                            partExpr.referencedColumns));
        }

        /** Evaluates {@code CAST(expr AS <type>)} for supported scalar target types. */
        public static ValueExpr cast(ValueExpr expr, String targetType) throws SQLException {
            final String normalized = normalizeCastType(targetType);
            return new ValueExpr(
                    (r, p) -> {
                        Object val = expr.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        return convertCastValue(val, normalized);
                    },
                    expr.referencedColumns);
        }

        private static String normalizeCastType(String rawType) throws SQLException {
            if (rawType == null || rawType.isBlank()) {
                throw new SQLException("CAST target type must not be empty.");
            }
            String upper = rawType.trim().toUpperCase(Locale.ROOT);
            switch (upper) {
                case "VARCHAR":
                case "CHAR":
                case "TEXT":
                case "DOUBLE":
                case "FLOAT":
                case "INTEGER":
                case "INT":
                case "BIGINT":
                case "LONG":
                case "DECIMAL":
                case "NUMERIC":
                case "DATE":
                case "BOOLEAN":
                    return upper;
                default:
                    throw new SQLException("Unsupported CAST target type: " + rawType);
            }
        }

        private static Object convertCastValue(Object val, String type) throws SQLException {
            switch (type) {
                case "VARCHAR":
                case "CHAR":
                case "TEXT":
                    return val.toString();
                case "DOUBLE":
                case "FLOAT":
                    return parseCastBigDecimal(val, type).doubleValue();
                case "INTEGER":
                case "INT":
                    return castToInteger(val, type);
                case "BIGINT":
                case "LONG":
                    return castToLong(val, type);
                case "DECIMAL":
                case "NUMERIC":
                    return parseCastBigDecimal(val, type);
                case "DATE":
                    return Date.valueOf(toLocalDate(val, "CAST AS DATE"));
                case "BOOLEAN":
                    return castToBoolean(val);
                default:
                    throw new SQLException("Unsupported CAST target type: " + type);
            }
        }

        private static BigDecimal parseCastBigDecimal(Object val, String type) throws SQLException {
            if (val instanceof Number) {
                return toBigDecimal(val, "CAST AS " + type);
            }
            if (val instanceof Boolean) {
                return ((Boolean) val) ? BigDecimal.ONE : BigDecimal.ZERO;
            }
            String text = val.toString().trim();
            try {
                return new BigDecimal(text);
            } catch (NumberFormatException e) {
                throw new SQLException("Cannot CAST value to " + type + ": " + val, e);
            }
        }

        private static Integer castToInteger(Object val, String type) throws SQLException {
            BigDecimal bd = parseCastBigDecimal(val, type);
            try {
                return bd.intValueExact();
            } catch (ArithmeticException e) {
                throw new SQLException("Cannot CAST value to " + type + ": " + val, e);
            }
        }

        private static Long castToLong(Object val, String type) throws SQLException {
            BigDecimal bd = parseCastBigDecimal(val, type);
            try {
                return bd.longValueExact();
            } catch (ArithmeticException e) {
                throw new SQLException("Cannot CAST value to " + type + ": " + val, e);
            }
        }

        private static Boolean castToBoolean(Object val) throws SQLException {
            if (val instanceof Boolean) {
                return (Boolean) val;
            }
            if (val instanceof Number) {
                return ((Number) val).doubleValue() != 0.0;
            }
            String text = val.toString().trim().toLowerCase(Locale.ROOT);
            if ("true".equals(text) || "1".equals(text)) {
                return Boolean.TRUE;
            }
            if ("false".equals(text) || "0".equals(text)) {
                return Boolean.FALSE;
            }
            throw new SQLException("Cannot CAST value to BOOLEAN: " + val);
        }

        /** Evaluates {@code REGEXP_LIKE(str, pattern)} using {@link Pattern} {@code find()}. */
        public static ValueExpr regexpLike(ValueExpr textExpr, ValueExpr patternExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object patternVal = patternExpr.evaluate(r, p);
                        if (textVal == null || patternVal == null) {
                            return null;
                        }
                        String pattern = patternVal.toString();
                        try {
                            return Pattern.compile(pattern).matcher(textVal.toString()).find();
                        } catch (PatternSyntaxException e) {
                            throw new SQLException("Invalid REGEXP_LIKE pattern: " + pattern, e);
                        }
                    },
                    union(textExpr.referencedColumns, patternExpr.referencedColumns));
        }

        /** Evaluates {@code REGEXP_REPLACE(str, pattern, replacement)}. */
        public static ValueExpr regexpReplace(
                ValueExpr textExpr, ValueExpr patternExpr, ValueExpr replacementExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object textVal = textExpr.evaluate(r, p);
                        Object patternVal = patternExpr.evaluate(r, p);
                        Object replVal = replacementExpr.evaluate(r, p);
                        if (textVal == null || patternVal == null || replVal == null) {
                            return null;
                        }
                        String pattern = patternVal.toString();
                        try {
                            return Pattern.compile(pattern)
                                    .matcher(textVal.toString())
                                    .replaceAll(replVal.toString());
                        } catch (IllegalArgumentException e) {
                            throw new SQLException(
                                    "Invalid REGEXP_REPLACE argument: " + e.getMessage(), e);
                        }
                    },
                    union(
                            union(textExpr.referencedColumns, patternExpr.referencedColumns),
                            replacementExpr.referencedColumns));
        }

        /** Evaluates {@code INITCAP(str)} capitalizing the first letter of each word. */
        public static ValueExpr initCap(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        String s = val.toString();
                        StringBuilder sb = new StringBuilder(s.length());
                        boolean nextUpper = true;
                        for (int i = 0; i < s.length(); i++) {
                            char ch = s.charAt(i);
                            if (Character.isLetterOrDigit(ch)) {
                                sb.append(
                                        nextUpper
                                                ? Character.toUpperCase(ch)
                                                : Character.toLowerCase(ch));
                                nextUpper = false;
                            } else {
                                sb.append(ch);
                                nextUpper = true;
                            }
                        }
                        return sb.toString();
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code SPACE(n)} returning {@code n} ASCII spaces (capped at {@code MAX_REPEAT_LENGTH}). */
        public static ValueExpr space(ValueExpr countExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = countExpr.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        long count = toLongArg(val, "SPACE");
                        if (count < 0 || count > MAX_REPEAT_LENGTH) {
                            throw new SQLException("SPACE count out of range: " + count);
                        }
                        return " ".repeat((int) count);
                    },
                    countExpr.referencedColumns);
        }

        /** Evaluates {@code ASCII(str)} returning the code point of the first character, or {@code 0} if empty. */
        public static ValueExpr ascii(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        String s = val.toString();
                        return s.isEmpty() ? 0L : (long) s.charAt(0);
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code CHR(code)} converting a Unicode code point to a single-character string. */
        public static ValueExpr chr(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        long code = toLongArg(val, "CHR");
                        if (!Character.isValidCodePoint((int) code)) {
                            throw new SQLException("CHR code point out of range: " + code);
                        }
                        return new String(Character.toChars((int) code));
                    },
                    arg.referencedColumns);
        }

        private static final int DAYS_IN_WEEK = 7;

        /**
         * Evaluates {@code DAYOFWEEK(date)} ({@code 1=Sunday .. 7=Saturday}) or {@code DAYOFYEAR(date)}
         * ({@code 1..366}).
         */
        public static ValueExpr dateCalendarPart(ValueExpr arg, boolean dayOfWeek) {
            String label = dayOfWeek ? "DAYOFWEEK" : "DAYOFYEAR";
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        LocalDate date = toLocalDate(val, label);
                        return dayOfWeek
                                ? (long) (date.getDayOfWeek().getValue() % DAYS_IN_WEEK + 1)
                                : (long) date.getDayOfYear();
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code LAST_DAY(date)} returning the last day of the date's month. */
        public static ValueExpr lastDay(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        LocalDate date = toLocalDate(val, "LAST_DAY");
                        return Date.valueOf(date.withDayOfMonth(date.lengthOfMonth()));
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code DATE_TRUNC(unit, date)} for {@code year}, {@code month}, or {@code day}. */
        public static ValueExpr dateTrunc(ValueExpr unitExpr, ValueExpr dateExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object unitVal = unitExpr.evaluate(r, p);
                        Object dateVal = dateExpr.evaluate(r, p);
                        if (unitVal == null || dateVal == null) {
                            return null;
                        }
                        LocalDate date = toLocalDate(dateVal, "DATE_TRUNC");
                        String unit = unitVal.toString().trim().toUpperCase(Locale.ROOT);
                        switch (unit) {
                            case "YEAR":
                                return Date.valueOf(date.withDayOfYear(1));
                            case "MONTH":
                                return Date.valueOf(date.withDayOfMonth(1));
                            case "DAY":
                                return Date.valueOf(date);
                            default:
                                throw new SQLException("Unsupported DATE_TRUNC unit: " + unitVal);
                        }
                    },
                    union(unitExpr.referencedColumns, dateExpr.referencedColumns));
        }

        /** Evaluates {@code LN(x)} (natural logarithm). */
        public static ValueExpr ln(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        double d = toBigDecimal(val, "LN").doubleValue();
                        if (d <= 0.0) {
                            throw new SQLException("LN argument must be > 0: " + d);
                        }
                        return Math.log(d);
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code EXP(x)} returning {@code e^x}. */
        public static ValueExpr exp(ValueExpr arg) {
            return new ValueExpr(
                    (r, p) -> {
                        Object val = arg.evaluate(r, p);
                        if (val == null) {
                            return null;
                        }
                        return Math.exp(toBigDecimal(val, "EXP").doubleValue());
                    },
                    arg.referencedColumns);
        }

        /** Evaluates {@code LOG(x)} (natural log) or {@code LOG(base, x)}. */
        public static ValueExpr log(ValueExpr firstExpr, ValueExpr secondExpr) {
            return new ValueExpr(
                    (r, p) -> {
                        Object firstVal = firstExpr.evaluate(r, p);
                        if (firstVal == null) {
                            return null;
                        }
                        if (secondExpr == null) {
                            double d = toBigDecimal(firstVal, "LOG").doubleValue();
                            if (d <= 0.0) {
                                throw new SQLException("LOG argument must be > 0: " + d);
                            }
                            return Math.log(d);
                        }
                        Object secondVal = secondExpr.evaluate(r, p);
                        if (secondVal == null) {
                            return null;
                        }
                        double base = toBigDecimal(firstVal, "LOG base").doubleValue();
                        double x = toBigDecimal(secondVal, "LOG value").doubleValue();
                        if (base <= 0.0 || base == 1.0 || x <= 0.0) {
                            throw new SQLException(
                                    "Invalid LOG arguments (base=" + base + ", x=" + x + ")");
                        }
                        return Math.log(x) / Math.log(base);
                    },
                    secondExpr == null
                            ? firstExpr.referencedColumns
                            : union(firstExpr.referencedColumns, secondExpr.referencedColumns));
        }

        private static long toLongArg(Object val, String label) throws SQLException {
            if (val instanceof Number) {
                return ((Number) val).longValue();
            }
            throw new SQLException(label + " must be numeric: " + val);
        }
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
        return isNull(ValueExpr.column(column), negated);
    }

    /** Creates an {@code IS NULL} or {@code IS NOT NULL} predicate over a value expression. */
    public static WherePredicate isNull(ValueExpr target, boolean negated) {
        return new WherePredicate(
                (r, p) -> {
                    boolean isNull = target.evaluate(r, p) == null;
                    return negated ? !isNull : isNull;
                },
                target.referencedColumns);
    }

    /**
     * Creates an {@code IS TRUE}, {@code IS FALSE}, {@code IS NOT TRUE}, or {@code IS NOT FALSE} predicate using SQL
     * three-valued logic for {@code NULL}.
     */
    public static WherePredicate isBoolean(ValueExpr target, boolean expected, boolean negated) {
        return new WherePredicate(
                (r, p) -> {
                    Object val = target.evaluate(r, p);
                    boolean matches = val instanceof Boolean && ((Boolean) val) == expected;
                    return negated ? !matches : matches;
                },
                target.referencedColumns);
    }

    /** Creates a binary comparison predicate against a literal or bound parameter. */
    public static WherePredicate comparison(
            String column, Op op, Object value, int paramIndex) {
        return comparison(ValueExpr.column(column), op, ValueExpr.operand(value, paramIndex));
    }

    /** Creates a binary comparison predicate between two columns on the same row. */
    public static WherePredicate comparisonColumns(String leftColumn, Op op, String rightColumn) {
        return comparison(ValueExpr.column(leftColumn), op, ValueExpr.column(rightColumn));
    }

    /** Creates a binary comparison predicate between two value expressions. */
    public static WherePredicate comparison(ValueExpr leftExpr, Op op, ValueExpr rightExpr) {
        return new WherePredicate(
                (r, p) -> {
                    Object left = leftExpr.evaluate(r, p);
                    Object right = rightExpr.evaluate(r, p);
                    if (left == null || right == null) {
                        return false;
                    }
                    return matchesOp(compareValues(left, right), op);
                },
                union(leftExpr.referencedColumns, rightExpr.referencedColumns));
    }

    /** Creates a {@code BETWEEN} or {@code NOT BETWEEN} predicate (inclusive bounds). */
    public static WherePredicate between(
            String column,
            Object low,
            int lowParam,
            Object high,
            int highParam,
            boolean negated) {
        return between(
                ValueExpr.column(column),
                ValueExpr.operand(low, lowParam),
                ValueExpr.operand(high, highParam),
                negated);
    }

    /** Creates a {@code BETWEEN} or {@code NOT BETWEEN} predicate over value expressions. */
    public static WherePredicate between(
            ValueExpr target, ValueExpr lowExpr, ValueExpr highExpr, boolean negated) {
        Set<String> cols = union(
                target.referencedColumns,
                union(lowExpr.referencedColumns, highExpr.referencedColumns));
        return new WherePredicate(
                (r, p) -> {
                    Object val = target.evaluate(r, p);
                    Object lo = lowExpr.evaluate(r, p);
                    Object hi = highExpr.evaluate(r, p);
                    if (val == null || lo == null || hi == null) {
                        return false;
                    }
                    boolean inRange = compareValues(val, lo) >= 0 && compareValues(val, hi) <= 0;
                    return negated ? !inRange : inRange;
                },
                cols);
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
        return like(
                ValueExpr.column(column),
                ValueExpr.operand(patternVal, paramIndex),
                escapeChar,
                negated,
                caseInsensitive);
    }

    /** Creates a {@code LIKE} / {@code ILIKE} predicate over value expressions. */
    public static WherePredicate like(
            ValueExpr target,
            ValueExpr patternExpr,
            char escapeChar,
            boolean negated,
            boolean caseInsensitive) {
        return new WherePredicate(
                (r, p) -> {
                    Object left = target.evaluate(r, p);
                    Object right = patternExpr.evaluate(r, p);
                    if (left == null || right == null) {
                        return false;
                    }
                    boolean matched =
                            compileLikePattern(String.valueOf(right), escapeChar, caseInsensitive)
                                    .matcher(String.valueOf(left))
                                    .matches();
                    return negated ? !matched : matched;
                },
                union(target.referencedColumns, patternExpr.referencedColumns));
    }

    /** Creates an {@code IN (...)} or {@code NOT IN (...)} predicate. */
    public static WherePredicate in(
            String column, List<Object> values, List<Integer> paramIndices, boolean negated) {
        List<ValueExpr> exprs = new ArrayList<>(values.size());
        for (int i = 0; i < values.size(); i++) {
            exprs.add(ValueExpr.operand(values.get(i), paramIndices.get(i)));
        }
        return in(ValueExpr.column(column), exprs, negated);
    }

    /** Creates an {@code IN (...)} or {@code NOT IN (...)} predicate over value expressions. */
    public static WherePredicate in(
            ValueExpr target, List<ValueExpr> candidates, boolean negated) {
        List<ValueExpr> safeCandidates = new ArrayList<>(candidates);
        Set<String> cols = new LinkedHashSet<>(target.referencedColumns);
        for (ValueExpr c : safeCandidates) {
            cols.addAll(c.referencedColumns);
        }
        return new WherePredicate(
                (r, p) -> {
                    Object left = target.evaluate(r, p);
                    if (left == null) {
                        return false;
                    }
                    for (ValueExpr candidateExpr : safeCandidates) {
                        Object candidate = candidateExpr.evaluate(r, p);
                        if (candidate != null && compareValues(left, candidate) == 0) {
                            return !negated;
                        }
                    }
                    return negated;
                },
                cols);
    }

    private static Set<String> union(Set<String> a, Set<String> b) {
        LinkedHashSet<String> merged = new LinkedHashSet<>(a);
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

    /** Compares two non-null SQL cell/expression values using SQLSheet ordering rules. */
    public static int compareValues(Object left, Object right) {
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
                    .atDate(LocalDate.EPOCH)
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
