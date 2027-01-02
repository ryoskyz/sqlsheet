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

import net.sf.jsqlparser.expression.BinaryExpression;
import net.sf.jsqlparser.expression.BooleanValue;
import net.sf.jsqlparser.expression.CaseExpression;
import net.sf.jsqlparser.expression.CastExpression;
import net.sf.jsqlparser.expression.DateTimeLiteralExpression;
import net.sf.jsqlparser.expression.DateValue;
import net.sf.jsqlparser.expression.DoubleValue;
import net.sf.jsqlparser.expression.Expression;
import net.sf.jsqlparser.expression.ExtractExpression;
import net.sf.jsqlparser.expression.Function;
import net.sf.jsqlparser.expression.LongValue;
import net.sf.jsqlparser.expression.NotExpression;
import net.sf.jsqlparser.expression.NullValue;
import net.sf.jsqlparser.expression.SignedExpression;
import net.sf.jsqlparser.expression.StringValue;
import net.sf.jsqlparser.expression.TimeKeyExpression;
import net.sf.jsqlparser.expression.TimeValue;
import net.sf.jsqlparser.expression.TimestampValue;
import net.sf.jsqlparser.expression.TrimFunction;
import net.sf.jsqlparser.expression.WhenClause;
import net.sf.jsqlparser.expression.operators.arithmetic.Addition;
import net.sf.jsqlparser.expression.operators.arithmetic.Division;
import net.sf.jsqlparser.expression.operators.arithmetic.Modulo;
import net.sf.jsqlparser.expression.operators.arithmetic.Multiplication;
import net.sf.jsqlparser.expression.operators.arithmetic.Subtraction;
import net.sf.jsqlparser.expression.operators.conditional.AndExpression;
import net.sf.jsqlparser.expression.operators.conditional.OrExpression;
import net.sf.jsqlparser.expression.operators.relational.Between;
import net.sf.jsqlparser.expression.operators.relational.ComparisonOperator;
import net.sf.jsqlparser.expression.operators.relational.EqualsTo;
import net.sf.jsqlparser.expression.operators.relational.ExpressionList;
import net.sf.jsqlparser.expression.operators.relational.GreaterThan;
import net.sf.jsqlparser.expression.operators.relational.GreaterThanEquals;
import net.sf.jsqlparser.expression.operators.relational.InExpression;
import net.sf.jsqlparser.expression.operators.relational.IsBooleanExpression;
import net.sf.jsqlparser.expression.operators.relational.IsNullExpression;
import net.sf.jsqlparser.expression.operators.relational.LikeExpression;
import net.sf.jsqlparser.expression.operators.relational.MinorThan;
import net.sf.jsqlparser.expression.operators.relational.MinorThanEquals;
import net.sf.jsqlparser.expression.operators.relational.NotEqualsTo;
import net.sf.jsqlparser.expression.operators.relational.ParenthesedExpressionList;
import net.sf.jsqlparser.parser.CCJSqlParserManager;
import net.sf.jsqlparser.schema.Table;
import net.sf.jsqlparser.statement.alter.Alter;
import net.sf.jsqlparser.statement.alter.AlterExpression;
import net.sf.jsqlparser.statement.alter.AlterOperation;
import net.sf.jsqlparser.statement.create.table.ColumnDefinition;
import net.sf.jsqlparser.statement.create.table.CreateTable;
import net.sf.jsqlparser.statement.delete.Delete;
import net.sf.jsqlparser.statement.drop.Drop;
import net.sf.jsqlparser.statement.insert.Insert;
import net.sf.jsqlparser.statement.select.AllColumns;
import net.sf.jsqlparser.statement.select.FromItem;
import net.sf.jsqlparser.statement.select.Limit;
import net.sf.jsqlparser.statement.select.Offset;
import net.sf.jsqlparser.statement.select.OrderByElement;
import net.sf.jsqlparser.statement.select.PlainSelect;
import net.sf.jsqlparser.statement.select.SelectItem;
import net.sf.jsqlparser.statement.select.Values;
import net.sf.jsqlparser.statement.truncate.Truncate;
import net.sf.jsqlparser.statement.update.Update;
import net.sf.jsqlparser.statement.update.UpdateSet;

import java.io.StringReader;
import java.sql.Date;
import java.sql.SQLException;
import java.sql.Time;
import java.sql.Timestamp;
import java.time.Instant;
import java.time.LocalDate;
import java.time.LocalTime;
import java.time.ZoneId;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;

/**
 * Wrapper around the JSQLParser which does all the real work. This class and the rest of the interface in the package
 * are here just to insulate the parent package from the particulars of a particular parser.
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class SqlSheetParser {

    /**
     * Excel silently truncates long sheet names to 31 chars. We may truncate table names explicitly for every usage.
     */
    private static final int MAX_SENSITIVE_SHEET_NAME_LEN = 31;
    private static final int THREE_ARGS = 3;

    private CCJSqlParserManager parser;
    private HavingContext activeHavingContext;

    private static final class HavingContext {
        private final Map<String, Integer> groupKeyMap;
        private final List<AggregateItem> aggregates;

        private HavingContext(Map<String, Integer> groupKeyMap, List<AggregateItem> aggregates) {
            this.groupKeyMap = groupKeyMap;
            this.aggregates = aggregates;
        }
    }

    // support for workaround until we get a fix for
    // http://sourceforge.net/forum/forum.php?thread_id=1975052&forum_id=360150
    private static String stripUnderscores(String columnName) {
        return columnName.replace('_', ' ');
    }

    private MetadataQueryStatement parseMetadataCommand(String rawSql) throws SQLException {
        String trimmed = rawSql.trim();
        if (trimmed.endsWith(";")) {
            trimmed = trimmed.substring(0, trimmed.length() - 1).trim();
        }
        String upper = trimmed.toUpperCase(Locale.ROOT);
        if (upper.matches("SHOW\\s+TABLES")) {
            return () -> MetadataQueryStatement.Kind.SHOW_TABLES;
        }
        String rest = null;
        if (upper.startsWith("DESCRIBE ")) {
            rest = trimmed.substring("DESCRIBE ".length()).trim();
        } else if (upper.startsWith("DESC ")) {
            rest = trimmed.substring("DESC ".length()).trim();
        }
        if (rest != null) {
            if (rest.isEmpty()) {
                throw new SQLException("DESCRIBE requires a table name.");
            }
            final String tableName = prepareTableIdentifier(rest);
            return new MetadataQueryStatement() {
                @Override
                public Kind getKind() {
                    return Kind.DESCRIBE;
                }

                @Override
                public String getTable() {
                    return tableName;
                }
            };
        }
        return null;
    }

    /** Parses a SQL statement into a SqlSheet {@link ParsedStatement}. */
    @SuppressWarnings("PMD.NPathComplexity")
    public ParsedStatement parse(String sql) throws SQLException {
        if (sql == null || sql.trim().isEmpty()) {
            throw new SQLException("SQL statement must not be null or empty");
        }
        MetadataQueryStatement metaCmd = parseMetadataCommand(sql);
        if (metaCmd != null) {
            return metaCmd;
        }
        if (parser == null) {
            parser = new CCJSqlParserManager();
        }
        net.sf.jsqlparser.statement.Statement statement;
        try {
            statement = parser.parse(new StringReader(sql));
        } catch (Exception e) {
            SQLException sq = new SQLException(e.getMessage(), e);
            throw sq;
        }
        //
        // SELECT
        //
        if (statement instanceof PlainSelect) {
            return parsePlainSelect((PlainSelect) statement);
        } else if (statement instanceof CreateTable) {
            return parseCreateTable((CreateTable) statement);
        } else
        //
        // INSERT INTO
        //
        if (statement instanceof Insert) {
            Insert insert = (Insert) statement;
            final String table = prepareTableIdentifier(insert.getTable().getName());
            List<net.sf.jsqlparser.schema.Column> cols = insert.getColumns();
            final List<String> names = new ArrayList<>();
            if (cols != null) {
                for (net.sf.jsqlparser.schema.Column cd : cols) {
                    names.add(prepareColumnIdentifier(stripUnderscores(cd.getColumnName())));
                }
            }
            if (insert.getSelect() instanceof PlainSelect) {
                final SelectStarStatement selectSource =
                        parsePlainSelect((PlainSelect) insert.getSelect());
                final List<String> unmodifiableNames = Collections.unmodifiableList(names);
                return new InsertIntoStatement() {
                    @Override
                    public String getTable() {
                        return table;
                    }

                    @Override
                    public List<String> getColumns() {
                        return unmodifiableNames;
                    }

                    @Override
                    public List<Object> getValues() {
                        return Collections.emptyList();
                    }

                    @Override
                    public List<List<Object>> getValueRows() {
                        return Collections.emptyList();
                    }

                    @Override
                    public SelectStarStatement getSelectSource() {
                        return selectSource;
                    }
                };
            }
            if (!(insert.getSelect() instanceof Values)) {
                throw new SQLException(
                        "INSERT must have a VALUES clause or a simple SELECT query.");
            }
            Values valuesClause = insert.getValues();
            List<List<Object>> parsedRows = parseInsertRows(valuesClause);
            final List<String> unmodifiableNames = Collections.unmodifiableList(names);
            final List<Object> firstRow = parsedRows.get(0);
            final List<List<Object>> unmodifiableRows = Collections.unmodifiableList(parsedRows);
            return new InsertIntoStatement() {
                @Override
                public String getTable() {
                    return table;
                }

                @Override
                public List<String> getColumns() {
                    return unmodifiableNames;
                }

                @Override
                public List<Object> getValues() {
                    return firstRow;
                }

                @Override
                public List<List<Object>> getValueRows() {
                    return unmodifiableRows;
                }
            };
        } else if (statement instanceof Alter) {
            return parseAlter((Alter) statement);
        } else if (statement instanceof Update) {
            return parseUpdate((Update) statement);
        } else if (statement instanceof Delete) {
            return parseDelete((Delete) statement);
        } else if (statement instanceof Truncate) {
            return parseTruncate((Truncate) statement);
        } else if (statement instanceof Drop) {
            Drop drop = (Drop) statement;
            final String table = prepareTableIdentifier(drop.getName().getName());
            final boolean ifExists = drop.isIfExists();
            return new DropTableStatement() {
                @Override
                public String getTable() {
                    return table;
                }

                @Override
                public boolean isIfExists() {
                    return ifExists;
                }
            };

        } else {
            throw new SQLException(
                    "Could not process " + sql + " (" + statement.getClass().getName() + ")");
        }
    }

    private SelectStarStatement parseFromLessSelect(PlainSelect select) throws SQLException {
        boolean hasInto = select.getIntoTables() != null && !select.getIntoTables().isEmpty();
        if (select.getGroupBy() != null
                || select.getHaving() != null
                || select.getWhere() != null
                || hasInto) {
            throw new SQLException(
                    "FROM-less SELECT does not support WHERE, GROUP BY, HAVING, or INTO.");
        }
        final int[] paramCounter = new int[] {0};
        if (!parseAggregates(select.getSelectItems(), paramCounter).isEmpty()) {
            throw new SQLException("FROM-less SELECT does not support aggregate functions.");
        }
        final List<SelectColumn> projectedColumns =
                parseSelectColumns(select.getSelectItems(), paramCounter);
        if (projectedColumns.isEmpty()) {
            throw new SQLException("SELECT * requires a FROM clause.");
        }
        for (SelectColumn col : projectedColumns) {
            if (col.getExpression() == null || !col.getExpression().getReferencedColumns().isEmpty()) {
                throw new SQLException(
                        "FROM-less SELECT must not reference columns: " + col.getLabel());
            }
        }
        final int[] limitOffset = parseLimitOffset(select.getLimit(), select.getOffset());
        return new SelectStarStatement() {
            @Override
            public String getTable() {
                return null;
            }

            @Override
            public List<SelectColumn> getProjectedColumns() {
                return projectedColumns;
            }

            @Override
            public int getLimit() {
                return limitOffset[0];
            }

            @Override
            public int getOffset() {
                return limitOffset[1];
            }
        };
    }

    private static void validatePlainSelect(PlainSelect select) throws SQLException {
        if (!(select.getFromItem() instanceof Table)) {
            throw new SQLException("Subselects not supported on Excel sheets.");
        }
        if (select.getDistinct() != null
                && select.getDistinct().getOnSelectItems() != null
                && !select.getDistinct().getOnSelectItems().isEmpty()) {
            throw new SQLException("DISTINCT ON is not supported on Excel sheets.");
        }
    }

    private String parseIntoTable(PlainSelect select) throws SQLException {
        List<Table> intoTables = select.getIntoTables();
        if (intoTables == null || intoTables.isEmpty()) {
            return null;
        }
        if (intoTables.size() != 1) {
            throw new SQLException("SELECT INTO supports only a single target table.");
        }
        String intoTable = prepareTableIdentifier(intoTables.get(0).getName());
        if (intoTable.isEmpty()) {
            throw new SQLException("Target table name must not be empty.");
        }
        return intoTable;
    }

    private SelectStarStatement parsePlainSelect(PlainSelect select) throws SQLException {
        if (select.getFromItem() == null) {
            return parseFromLessSelect(select);
        }
        validatePlainSelect(select);
        if (select.getGroupBy() != null || select.getHaving() != null) {
            return parseGroupedSelect(select);
        }
        final String intoTable = parseIntoTable(select);
        final FromItem from = select.getFromItem();
        final boolean distinct = select.getDistinct() != null;
        final int[] paramCounter = new int[] {0};
        final List<AggregateItem> aggregates =
                parseAggregates(select.getSelectItems(), paramCounter);
        final boolean hasAggregates = !aggregates.isEmpty();
        final boolean isCount = hasAggregates
                && aggregates.size() == 1
                && aggregates.get(0).getType() == AggregateItem.FunctionType.COUNT
                && !aggregates.get(0).isDistinct();
        final List<SelectColumn> projectedColumns = hasAggregates
                ? Collections.emptyList()
                : parseSelectColumns(select.getSelectItems(), paramCounter);
        final WherePredicate wherePredicate = parseWhere(select.getWhere(), paramCounter);
        final List<OrderByItem> orderByItems = hasAggregates
                ? Collections.emptyList()
                : parseOrderBy(select.getOrderByElements(), paramCounter);
        final int[] limitOffset = parseLimitOffset(select.getLimit(), select.getOffset());
        final WherePredicate.ValueExpr countExpr =
                isCount ? aggregates.get(0).getExpr() : null;
        final String countLabel = isCount ? aggregates.get(0).getLabel() : "COUNT(*)";
        if (hasAggregates && distinct) {
            throw new SQLException("SELECT DISTINCT with aggregate functions is not supported.");
        }
        return buildSelectStatement(
                prepareTableIdentifier(((Table) from).getName().replace("\"", "")),
                orderByItems,
                wherePredicate,
                limitOffset,
                projectedColumns,
                distinct,
                isCount,
                countExpr,
                countLabel,
                aggregates,
                intoTable,
                Collections.emptyList(),
                null,
                Collections.emptyList());
    }

    private static SelectStarStatement buildSelectStatement(
            String table,
            List<OrderByItem> orderByItems,
            WherePredicate wherePredicate,
            int[] limitOffset,
            List<SelectColumn> projectedColumns,
            boolean distinct,
            boolean isCount,
            WherePredicate.ValueExpr countExpr,
            String countLabel,
            List<AggregateItem> aggregates,
            String intoTable,
            List<WherePredicate.ValueExpr> groupBy,
            WherePredicate having,
            List<GroupedSelectItem> groupedItems) {
        return new SelectStarStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<OrderByItem> getOrderBy() {
                return orderByItems;
            }

            @Override
            public WherePredicate getWhere() {
                return wherePredicate;
            }

            @Override
            public int getLimit() {
                return limitOffset[0];
            }

            @Override
            public int getOffset() {
                return limitOffset[1];
            }

            @Override
            public List<SelectColumn> getProjectedColumns() {
                return projectedColumns;
            }

            @Override
            public boolean isDistinct() {
                return distinct;
            }

            @Override
            public boolean isCountQuery() {
                return isCount;
            }

            @Override
            public WherePredicate.ValueExpr getCountExpr() {
                return countExpr;
            }

            @Override
            public String getCountLabel() {
                return countLabel;
            }

            @Override
            public List<AggregateItem> getAggregates() {
                return aggregates;
            }

            @Override
            public String getIntoTable() {
                return intoTable;
            }

            @Override
            public List<WherePredicate.ValueExpr> getGroupBy() {
                return groupBy;
            }

            @Override
            public WherePredicate getHaving() {
                return having;
            }

            @Override
            public List<GroupedSelectItem> getGroupedSelectItems() {
                return groupedItems;
            }
        };
    }

    private SelectStarStatement parseGroupedSelect(PlainSelect select) throws SQLException {
        final String intoTable = parseIntoTable(select);
        final FromItem from = select.getFromItem();
        if (select.getDistinct() != null) {
            throw new SQLException("SELECT DISTINCT with GROUP BY/HAVING is not supported.");
        }
        final int[] paramCounter = new int[] {0};
        final List<WherePredicate.ValueExpr> groupByExprs = new ArrayList<>();
        final Map<String, Integer> groupKeyMap = new HashMap<>();
        if (select.getGroupBy() != null) {
            ExpressionList<?> gExprs = select.getGroupBy().getGroupByExpressionList();
            if (gExprs != null) {
                for (Expression gExpr : gExprs) {
                    String key = normalizeExprKey(gExpr);
                    if (!groupKeyMap.containsKey(key)) {
                        groupKeyMap.put(key, groupByExprs.size());
                        groupByExprs.add(parseValueExpr(gExpr, paramCounter));
                    }
                }
            }
        }
        final List<AggregateItem> aggregates = new ArrayList<>();
        final List<GroupedSelectItem> groupedItems =
                parseGroupedSelectItems(select.getSelectItems(), paramCounter, groupKeyMap, aggregates);
        final WherePredicate wherePredicate = parseWhere(select.getWhere(), paramCounter);
        final WherePredicate havingPredicate;
        if (select.getHaving() != null) {
            activeHavingContext = new HavingContext(groupKeyMap, aggregates);
            try {
                havingPredicate = parseWhere(select.getHaving(), paramCounter);
            } finally {
                activeHavingContext = null;
            }
        } else {
            havingPredicate = null;
        }
        final List<OrderByItem> orderByItems =
                parseGroupedOrderBy(select.getOrderByElements(), groupedItems, groupKeyMap, aggregates, paramCounter);
        final int[] limitOffset = parseLimitOffset(select.getLimit(), select.getOffset());
        final List<WherePredicate.ValueExpr> safeGroupBy = Collections.unmodifiableList(groupByExprs);
        final List<AggregateItem> safeAggregates = Collections.unmodifiableList(aggregates);
        final List<GroupedSelectItem> safeGroupedItems = Collections.unmodifiableList(groupedItems);
        return buildSelectStatement(
                prepareTableIdentifier(((Table) from).getName().replace("\"", "")),
                orderByItems,
                wherePredicate,
                limitOffset,
                Collections.emptyList(),
                false,
                false,
                null,
                "COUNT(*)",
                safeAggregates,
                intoTable,
                safeGroupBy,
                havingPredicate,
                safeGroupedItems);
    }

    private List<GroupedSelectItem> parseGroupedSelectItems(
            List<SelectItem<?>> selectItems,
            int[] paramCounter,
            Map<String, Integer> groupKeyMap,
            List<AggregateItem> aggregates)
            throws SQLException {
        if (selectItems == null || selectItems.isEmpty()) {
            throw new SQLException("SELECT must specify one or more columns or aggregates.");
        }
        List<GroupedSelectItem> result = new ArrayList<>(selectItems.size());
        for (SelectItem<?> item : selectItems) {
            Expression expr = item.getExpression();
            String label = item.getAlias() != null
                    ? prepareColumnIdentifier(item.getAlias().getName())
                    : expr.toString();
            if (resolveAggregateType(expr) != null) {
                int aggIdx = aggregates.size();
                aggregates.add(parseSingleAggregate(item, paramCounter));
                result.add(GroupedSelectItem.forAggregate(aggIdx, label));
            } else {
                Integer keyIdx = groupKeyMap.get(normalizeExprKey(expr));
                if (keyIdx == null) {
                    throw new SQLException(
                            "SELECT expression must appear in GROUP BY or be an aggregate: "
                                    + expr);
                }
                result.add(GroupedSelectItem.forKey(keyIdx, label));
            }
        }
        return result;
    }

    private List<OrderByItem> parseGroupedOrderBy(
            List<OrderByElement> elements,
            List<GroupedSelectItem> groupedItems,
            Map<String, Integer> groupKeyMap,
            List<AggregateItem> aggregates,
            int[] paramCounter)
            throws SQLException {
        return mapOrderBy(
                elements,
                elem -> buildGroupedOrderByItem(
                        elem, groupedItems, groupKeyMap, aggregates, paramCounter));
    }

    @FunctionalInterface
    private interface OrderByElementMapper {
        OrderByItem map(OrderByElement elem) throws SQLException;
    }

    private static List<OrderByItem> mapOrderBy(
            List<OrderByElement> elements, OrderByElementMapper mapper) throws SQLException {
        if (elements == null || elements.isEmpty()) {
            return Collections.emptyList();
        }
        List<OrderByItem> items = new ArrayList<>(elements.size());
        for (OrderByElement elem : elements) {
            items.add(mapper.map(elem));
        }
        return Collections.unmodifiableList(items);
    }

    private OrderByItem buildGroupedOrderByItem(
            OrderByElement elem,
            List<GroupedSelectItem> groupedItems,
            Map<String, Integer> groupKeyMap,
            List<AggregateItem> aggregates,
            int[] paramCounter)
            throws SQLException {
        boolean asc = elem.isAsc();
        OrderByItem.NullOrdering nullOrdering = toNullOrdering(elem.getNullOrdering());
        Expression expr = elem.getExpression();
        if (expr instanceof LongValue) {
            int idx = Math.toIntExact(((LongValue) expr).getValue());
            if (idx <= 0 || idx > groupedItems.size()) {
                throw new SQLException("ORDER BY column index out of bounds: " + idx);
            }
            return new OrderByItem(idx, asc, nullOrdering);
        }
        if (resolveAggregateType(expr) != null) {
            int aggIdx = aggregates.size();
            aggregates.add(parseSingleAggregate(new SelectItem<>((Function) expr), paramCounter));
            return new OrderByItem("__agg_" + aggIdx, asc, nullOrdering);
        }
        String raw = expr instanceof net.sf.jsqlparser.schema.Column
                ? prepareColumnIdentifier(((net.sf.jsqlparser.schema.Column) expr).getColumnName())
                : expr.toString();
        Integer keyIdx = groupKeyMap.get(normalizeExprKey(expr));
        if (keyIdx != null && findGroupedLabelIndex(groupedItems, raw) < 0) {
            return new OrderByItem("__key_" + keyIdx, asc, nullOrdering);
        }
        return new OrderByItem(raw, asc, nullOrdering);
    }

    private static int findGroupedLabelIndex(List<GroupedSelectItem> items, String label) {
        for (int i = 0; i < items.size(); i++) {
            if (items.get(i).getLabel().equalsIgnoreCase(label)) {
                return i;
            }
        }
        return -1;
    }

    private static String normalizeExprKey(Expression expr) {
        return expr.toString().replace("\"", "").replaceAll("\\s+", "").toUpperCase(Locale.ROOT);
    }

    private TruncateTableStatement parseTruncate(Truncate truncate) throws SQLException {
        if (truncate.getCascade()) {
            throw new SQLException("TRUNCATE ... CASCADE is not supported.");
        }
        final String table = prepareTableIdentifier(truncate.getTable().getName());
        return () -> table;
    }

    private CreateTableStatement parseCreateTable(CreateTable ct) throws SQLException {
        final String table = prepareTableIdentifier(ct.getTable().getName());
        final boolean ifNotExists = ct.isIfNotExists();
        if (ct.getSelect() != null) {
            if (!(ct.getSelect() instanceof PlainSelect)) {
                throw new SQLException(
                        "Unsupported CREATE TABLE ... AS query: " + ct.getSelect());
            }
            return newCreateTableStatement(
                    table,
                    Collections.emptyList(),
                    Collections.emptyList(),
                    ifNotExists,
                    parsePlainSelect((PlainSelect) ct.getSelect()));
        }
        List<ColumnDefinition> cols = ct.getColumnDefinitions();
        final List<String> names = new ArrayList<>();
        final List<String> types = new ArrayList<>();
        if (cols != null) {
            for (ColumnDefinition cd : cols) {
                names.add(prepareColumnIdentifier(stripUnderscores(cd.getColumnName())));
                types.add(cd.getColDataType().getDataType());
            }
        }
        return newCreateTableStatement(
                table,
                Collections.unmodifiableList(names),
                Collections.unmodifiableList(types),
                ifNotExists,
                null);
    }

    private static CreateTableStatement newCreateTableStatement(
            String table,
            List<String> names,
            List<String> types,
            boolean ifNotExists,
            SelectStarStatement selectSource) {
        return new CreateTableStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return names;
            }

            @Override
            public List<String> getTypes() {
                return types;
            }

            @Override
            public boolean isIfNotExists() {
                return ifNotExists;
            }

            @Override
            public SelectStarStatement getSelectSource() {
                return selectSource;
            }
        };
    }

    private AlterTableStatement parseAlter(Alter alter) throws SQLException {
        List<AlterExpression> expressions = alter.getAlterExpressions();
        final String table = prepareTableIdentifier(alter.getTable().getName());
        final boolean ifExists = alter.isUseTableIfExists();
        if (expressions.stream().allMatch(e -> e.getOperation() == AlterOperation.DROP)
                && !expressions.isEmpty()) {
            return parseAlterDrops(table, ifExists, expressions);
        }
        if (expressions.size() == 1
                && expressions.get(0).getOperation() == AlterOperation.RENAME) {
            return parseAlterRenameColumn(table, ifExists, expressions.get(0));
        }
        if (expressions.size() == 1
                && expressions.get(0).getOperation() == AlterOperation.RENAME_TABLE) {
            return parseAlterRenameTable(table, ifExists, expressions.get(0));
        }
        final List<String> names = new ArrayList<>();
        final List<String> types = new ArrayList<>();
        final List<Boolean> colIfNotExists = new ArrayList<>();
        for (AlterExpression expr : expressions) {
            if (expr.getOperation() != AlterOperation.ADD) {
                throw new SQLException(
                        "Unsupported ALTER TABLE operation: " + expr.getOperation());
            }
            List<AlterExpression.ColumnDataType> cols = expr.getColDataTypeList();
            if (cols == null || cols.isEmpty()) {
                throw new SQLException("Unsupported ALTER TABLE ADD clause: " + expr);
            }
            boolean exprIfNotExists = expr.isUseIfNotExists();
            for (AlterExpression.ColumnDataType cd : cols) {
                names.add(prepareColumnIdentifier(stripUnderscores(cd.getColumnName())));
                types.add(cd.getColDataType().getDataType());
                colIfNotExists.add(exprIfNotExists);
            }
        }
        final List<String> unmodifiableNames = Collections.unmodifiableList(names);
        final List<String> unmodifiableTypes = Collections.unmodifiableList(types);
        final List<Boolean> unmodifiableIfNotExists = Collections.unmodifiableList(colIfNotExists);
        return new AlterTableStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return unmodifiableNames;
            }

            @Override
            public List<String> getTypes() {
                return unmodifiableTypes;
            }

            @Override
            public boolean isIfExists() {
                return ifExists;
            }

            @Override
            public boolean isColumnIfNotExists(int index) {
                return unmodifiableIfNotExists.get(index);
            }
        };
    }

    private AlterTableStatement parseAlterDrops(
            String table, boolean tableIfExists, List<AlterExpression> expressions)
            throws SQLException {
        final List<String> targets = new ArrayList<>(expressions.size());
        final List<Boolean> ifExistsFlags = new ArrayList<>(expressions.size());
        for (AlterExpression expr : expressions) {
            String colName = expr.getColumnName();
            if (colName == null || colName.isBlank()) {
                throw new SQLException("Unsupported ALTER TABLE DROP clause: " + expr);
            }
            targets.add(prepareColumnIdentifier(stripUnderscores(colName)));
            ifExistsFlags.add(expr.isUsingIfExists());
        }
        final List<String> unmodifiableTargets = Collections.unmodifiableList(targets);
        final List<Boolean> unmodifiableFlags = Collections.unmodifiableList(ifExistsFlags);
        return new AlterTableStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return unmodifiableTargets;
            }

            @Override
            public List<String> getTypes() {
                return Collections.emptyList();
            }

            @Override
            public boolean isIfExists() {
                return tableIfExists;
            }

            @Override
            public Operation getOperation() {
                return Operation.DROP;
            }

            @Override
            public boolean isColumnIfExists() {
                return unmodifiableFlags.get(0);
            }

            @Override
            public boolean isColumnIfExists(int index) {
                return unmodifiableFlags.get(index);
            }
        };
    }

    private AlterTableStatement parseAlterRenameColumn(
            String table, boolean tableIfExists, AlterExpression expr) throws SQLException {
        String oldName = expr.getColumnOldName();
        String newName = expr.getColumnName();
        if (oldName == null || oldName.isBlank() || newName == null || newName.isBlank()) {
            throw new SQLException("Unsupported ALTER TABLE RENAME clause: " + expr);
        }
        final String preparedOld = prepareColumnIdentifier(stripUnderscores(oldName));
        final String preparedNew = prepareColumnIdentifier(stripUnderscores(newName));
        return new AlterTableStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return List.of(preparedNew);
            }

            @Override
            public List<String> getTypes() {
                return Collections.emptyList();
            }

            @Override
            public boolean isIfExists() {
                return tableIfExists;
            }

            @Override
            public Operation getOperation() {
                return Operation.RENAME_COLUMN;
            }

            @Override
            public String getOldColumn() {
                return preparedOld;
            }

            @Override
            public String getNewColumn() {
                return preparedNew;
            }
        };
    }

    private AlterTableStatement parseAlterRenameTable(
            String table, boolean tableIfExists, AlterExpression expr) throws SQLException {
        String rawNew = expr.getNewTableName();
        if (rawNew == null || rawNew.isBlank()) {
            throw new SQLException("Unsupported ALTER TABLE RENAME TO clause: " + expr);
        }
        final String preparedNew = prepareTableIdentifier(rawNew);
        if (preparedNew.isEmpty()) {
            throw new SQLException("New table name must not be empty.");
        }
        return new AlterTableStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return Collections.emptyList();
            }

            @Override
            public List<String> getTypes() {
                return Collections.emptyList();
            }

            @Override
            public boolean isIfExists() {
                return tableIfExists;
            }

            @Override
            public Operation getOperation() {
                return Operation.RENAME_TABLE;
            }

            @Override
            public String getNewTable() {
                return preparedNew;
            }
        };
    }

    private UpdateStatement parseUpdate(Update update) throws SQLException {
        boolean hasJoins = update.getStartJoins() != null && !update.getStartJoins().isEmpty();
        if (update.getFromItem() != null || hasJoins) {
            throw new SQLException("UPDATE with FROM/JOIN is not supported.");
        }
        final String table = prepareTableIdentifier(update.getTable().getName());
        List<String> cols = new ArrayList<>();
        List<Object> vals = new ArrayList<>();
        List<Integer> paramIndices = new ArrayList<>();
        int[] paramCounter = new int[] {0};
        for (UpdateSet set : update.getUpdateSets()) {
            List<net.sf.jsqlparser.schema.Column> setCols = set.getColumns();
            ExpressionList<?> setVals = set.getValues();
            if (setCols.size() != setVals.size()) {
                throw new SQLException("UPDATE SET column/value count mismatch.");
            }
            for (int i = 0; i < setCols.size(); i++) {
                cols.add(prepareColumnIdentifier(stripUnderscores(setCols.get(i).getColumnName())));
                Object val = parseValue(setVals.get(i));
                vals.add(val);
                paramIndices.add(val instanceof JdbcParameter ? paramCounter[0]++ : -1);
            }
        }
        final List<String> unmodCols = Collections.unmodifiableList(cols);
        final List<Object> unmodVals = Collections.unmodifiableList(vals);
        final List<Integer> unmodParams = Collections.unmodifiableList(paramIndices);
        final WherePredicate where = parseWhere(update.getWhere(), paramCounter);
        return new UpdateStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public List<String> getColumns() {
                return unmodCols;
            }

            @Override
            public List<Object> getValues() {
                return unmodVals;
            }

            @Override
            public List<Integer> getValueParamIndices() {
                return unmodParams;
            }

            @Override
            public WherePredicate getWhere() {
                return where;
            }
        };
    }

    private DeleteStatement parseDelete(Delete delete) throws SQLException {
        if (delete.getJoins() != null && !delete.getJoins().isEmpty()) {
            throw new SQLException("DELETE with JOIN is not supported.");
        }
        final String table = prepareTableIdentifier(delete.getTable().getName());
        final WherePredicate where = parseWhere(delete.getWhere(), new int[] {0});
        return new DeleteStatement() {
            @Override
            public String getTable() {
                return table;
            }

            @Override
            public WherePredicate getWhere() {
                return where;
            }
        };
    }

    /** Parses a literal, signed number, {@code NULL}, or JDBC parameter expression. */
    Object parseValue(Expression exp) throws SQLException {
        if (exp instanceof StringValue) {
            return ((StringValue) exp).getValue();
        } else if (exp instanceof DateValue) {
            return ((DateValue) exp).getValue();
        } else if (exp instanceof DateTimeLiteralExpression) {
            return parseDateTimeLiteral((DateTimeLiteralExpression) exp);
        } else if (exp instanceof TimeKeyExpression) {
            return parseTimeKey((TimeKeyExpression) exp);
        } else if (exp instanceof TimestampValue) {
            return ((TimestampValue) exp).getValue();
        } else if (exp instanceof TimeValue) {
            return ((TimeValue) exp).getValue();
        } else if (exp instanceof DoubleValue) {
            return ((DoubleValue) exp).getValue();
        } else if (exp instanceof LongValue) {
            return ((LongValue) exp).getValue();
        } else if (exp instanceof BooleanValue) {
            return ((BooleanValue) exp).getValue();
        } else if (exp instanceof SignedExpression) {
            SignedExpression signed = (SignedExpression) exp;
            Object inner = parseValue(signed.getExpression());
            if (signed.getSign() == '-') {
                if (inner instanceof Long) {
                    return -((Long) inner);
                }
                if (inner instanceof Double) {
                    return -((Double) inner);
                }
            }
            return inner;
        } else if (exp instanceof NullValue) {
            return null;
        } else if (exp instanceof net.sf.jsqlparser.expression.JdbcParameter) {
            return JdbcParameter.INSTANCE;
        } else {
            throw new SQLException(
                    "Cannot handle expression of class "
                            + exp.getClass().getName()
                            + ", value = "
                            + exp);
        }
    }

    /** Parses a SQL {@code WHERE} expression into a reusable {@link WherePredicate}. */
    WherePredicate parseWhere(Expression expr, int[] paramCounter) throws SQLException {
        if (expr == null) {
            return null;
        }
        if (expr instanceof ParenthesedExpressionList) {
            ParenthesedExpressionList<?> paren = (ParenthesedExpressionList<?>) expr;
            if (paren.size() == 1 && paren.get(0) != null) {
                return parseWhere(paren.get(0), paramCounter);
            }
            throw new SQLException("Unsupported parenthesized WHERE expression: " + expr);
        }
        if (expr instanceof AndExpression) {
            AndExpression and = (AndExpression) expr;
            return WherePredicate.and(
                    parseWhere(and.getLeftExpression(), paramCounter),
                    parseWhere(and.getRightExpression(), paramCounter));
        }
        if (expr instanceof OrExpression) {
            OrExpression or = (OrExpression) expr;
            return WherePredicate.or(
                    parseWhere(or.getLeftExpression(), paramCounter),
                    parseWhere(or.getRightExpression(), paramCounter));
        }
        if (expr instanceof NotExpression) {
            return WherePredicate.not(
                    parseWhere(((NotExpression) expr).getExpression(), paramCounter));
        }
        return parseAtomicWhere(expr, paramCounter);
    }

    private WherePredicate parseAtomicWhere(Expression expr, int[] paramCounter)
            throws SQLException {
        if (expr instanceof IsNullExpression) {
            IsNullExpression isNull = (IsNullExpression) expr;
            WherePredicate.ValueExpr target =
                    parseValueExpr(isNull.getLeftExpression(), paramCounter);
            return WherePredicate.isNull(target, isNull.isNot());
        }
        if (expr instanceof IsBooleanExpression) {
            IsBooleanExpression isBool = (IsBooleanExpression) expr;
            WherePredicate.ValueExpr target =
                    parseValueExpr(isBool.getLeftExpression(), paramCounter);
            return WherePredicate.isBoolean(target, isBool.isTrue(), isBool.isNot());
        }
        if (expr instanceof LikeExpression) {
            return parseLikeExpression((LikeExpression) expr, paramCounter);
        }
        if (expr instanceof Between) {
            return parseBetweenExpression((Between) expr, paramCounter);
        }
        if (expr instanceof InExpression) {
            return parseInExpression((InExpression) expr, paramCounter);
        }
        if (expr instanceof ComparisonOperator) {
            ComparisonOperator cmp = (ComparisonOperator) expr;
            WherePredicate.ValueExpr left = parseValueExpr(cmp.getLeftExpression(), paramCounter);
            WherePredicate.ValueExpr right = parseValueExpr(cmp.getRightExpression(), paramCounter);
            return WherePredicate.comparison(left, toComparisonOp(cmp), right);
        }
        if (expr instanceof Function
                && "REGEXP_LIKE".equalsIgnoreCase(((Function) expr).getName())) {
            WherePredicate.ValueExpr fnExpr = parseWhereFunction((Function) expr, paramCounter);
            return WherePredicate.comparison(
                    fnExpr,
                    WherePredicate.Op.EQ,
                    WherePredicate.ValueExpr.operand(Boolean.TRUE, -1));
        }
        throw new SQLException("Unsupported WHERE expression: " + expr);
    }

    private List<List<Object>> parseInsertRows(Values valuesClause) throws SQLException {
        ExpressionList<?> exprs = valuesClause.getExpressions();
        boolean multiRow = !exprs.isEmpty() && exprs.get(0) instanceof ParenthesedExpressionList;
        List<List<Object>> rows = new ArrayList<>();
        if (multiRow) {
            for (Expression rowExpr : exprs) {
                if (!(rowExpr instanceof ParenthesedExpressionList)) {
                    throw new SQLException("Malformed multi-row INSERT VALUES: " + rowExpr);
                }
                List<Object> rowVals = new ArrayList<>();
                for (Expression exp : (ParenthesedExpressionList<?>) rowExpr) {
                    rowVals.add(parseValue(exp));
                }
                rows.add(Collections.unmodifiableList(rowVals));
            }
        } else {
            List<Object> single = new ArrayList<>();
            for (Expression exp : exprs) {
                single.add(parseValue(exp));
            }
            rows.add(Collections.unmodifiableList(single));
        }
        return rows;
    }

    private int[] parseLimitOffset(Limit limit, Offset offset) throws SQLException {
        int limitVal = -1;
        int offsetVal = 0;
        if (limit != null) {
            if (limit.getRowCount() != null) {
                limitVal = parseNonNegativeInt(limit.getRowCount(), "LIMIT");
            }
            if (limit.getOffset() != null) {
                offsetVal = parseNonNegativeInt(limit.getOffset(), "OFFSET");
            }
        }
        if (offset != null && offset.getOffset() != null) {
            offsetVal = parseNonNegativeInt(offset.getOffset(), "OFFSET");
        }
        return new int[] {limitVal, offsetVal};
    }

    private int parseNonNegativeInt(Expression expr, String clause) throws SQLException {
        Object val = parseValue(expr);
        if (!(val instanceof Long)) {
            throw new SQLException(clause + " requires a non-negative integer literal: " + expr);
        }
        int num = Math.toIntExact((Long) val);
        if (num < 0) {
            throw new SQLException(clause + " must be non-negative: " + num);
        }
        return num;
    }

    private Object parseDateTimeLiteral(DateTimeLiteralExpression expr) throws SQLException {
        String raw = expr.getValue();
        if (raw != null && raw.length() >= 2 && raw.startsWith("'") && raw.endsWith("'")) {
            raw = raw.substring(1, raw.length() - 1);
        }
        try {
            switch (expr.getType()) {
                case DATE:
                    return Date.valueOf(raw);
                case TIME:
                    return Time.valueOf(raw);
                case TIMESTAMP:
                    return Timestamp.valueOf(raw);
                default:
                    throw new SQLException("Unsupported date/time literal type: " + expr.getType());
            }
        } catch (IllegalArgumentException e) {
            throw new SQLException("Invalid " + expr.getType() + " literal: " + expr.getValue(), e);
        }
    }

    private Object parseTimeKey(TimeKeyExpression expr) throws SQLException {
        String key = expr.getStringValue().toUpperCase(Locale.ROOT);
        switch (key) {
            case "CURRENT_DATE":
                return Date.valueOf(LocalDate.now(ZoneId.systemDefault()));
            case "CURRENT_TIME":
                return Time.valueOf(LocalTime.now(ZoneId.systemDefault()));
            case "CURRENT_TIMESTAMP":
                return Timestamp.from(Instant.now());
            default:
                throw new SQLException("Unsupported time keyword: " + expr.getStringValue());
        }
    }

    private WherePredicate parseLikeExpression(LikeExpression like, int[] paramCounter)
            throws SQLException {
        LikeExpression.KeyWord kw = like.getLikeKeyWord();
        if (kw != LikeExpression.KeyWord.LIKE && kw != LikeExpression.KeyWord.ILIKE) {
            throw new SQLException("Unsupported LIKE operator: " + kw);
        }
        boolean caseInsensitive = kw == LikeExpression.KeyWord.ILIKE;
        WherePredicate.ValueExpr target = parseValueExpr(like.getLeftExpression(), paramCounter);
        WherePredicate.ValueExpr pattern = parseValueExpr(like.getRightExpression(), paramCounter);
        char escapeChar = '\0';
        Expression escapeExpr = like.getEscape();
        if (escapeExpr != null) {
            Object escVal = parseValue(escapeExpr);
            String escStr = escVal != null ? String.valueOf(escVal) : "";
            if (escStr.length() != 1) {
                throw new SQLException("LIKE ESCAPE must be a single character: " + escStr);
            }
            escapeChar = escStr.charAt(0);
        }
        return WherePredicate.like(target, pattern, escapeChar, like.isNot(), caseInsensitive);
    }

    private WherePredicate parseBetweenExpression(Between between, int[] paramCounter)
            throws SQLException {
        WherePredicate.ValueExpr target =
                parseValueExpr(between.getLeftExpression(), paramCounter);
        WherePredicate.ValueExpr low =
                parseValueExpr(between.getBetweenExpressionStart(), paramCounter);
        WherePredicate.ValueExpr high =
                parseValueExpr(between.getBetweenExpressionEnd(), paramCounter);
        return WherePredicate.between(target, low, high, between.isNot());
    }

    private WherePredicate parseInExpression(InExpression in, int[] paramCounter)
            throws SQLException {
        WherePredicate.ValueExpr target = parseValueExpr(in.getLeftExpression(), paramCounter);
        Expression right = in.getRightExpression();
        if (!(right instanceof ExpressionList)) {
            throw new SQLException("Subselects in IN clause are not supported: " + in);
        }
        ExpressionList<?> list = (ExpressionList<?>) right;
        List<WherePredicate.ValueExpr> candidates = new ArrayList<>(list.size());
        for (Expression item : list) {
            candidates.add(parseValueExpr(item, paramCounter));
        }
        return WherePredicate.in(target, candidates, in.isNot());
    }

    private WherePredicate.ValueExpr parseValueExpr(Expression expr, int[] paramCounter)
            throws SQLException {
        if (activeHavingContext != null) {
            WherePredicate.ValueExpr havingExpr =
                    resolveHavingValueExpr(expr, paramCounter, activeHavingContext);
            if (havingExpr != null) {
                return havingExpr;
            }
        }
        return parseStandardValueExpr(expr, paramCounter);
    }

    private WherePredicate.ValueExpr parseStandardValueExpr(Expression expr, int[] paramCounter)
            throws SQLException {
        if (expr instanceof net.sf.jsqlparser.schema.Column) {
            String col = prepareColumnIdentifier(
                    ((net.sf.jsqlparser.schema.Column) expr).getColumnName());
            return WherePredicate.ValueExpr.column(col);
        }
        WherePredicate.ValueExpr funcExpr = parseFunctionOrSpecialExpr(expr, paramCounter);
        if (funcExpr != null) {
            return funcExpr;
        }
        WherePredicate.ArithOp arithOp = toArithOp(expr);
        if (arithOp != null) {
            BinaryExpression bin = (BinaryExpression) expr;
            return WherePredicate.ValueExpr.arithmetic(
                    parseValueExpr(bin.getLeftExpression(), paramCounter),
                    arithOp,
                    parseValueExpr(bin.getRightExpression(), paramCounter));
        }
        if (expr instanceof SignedExpression) {
            WherePredicate.ValueExpr signedExpr =
                    parseSignedValueExpr((SignedExpression) expr, paramCounter);
            if (signedExpr != null) {
                return signedExpr;
            }
        }
        if (expr instanceof ParenthesedExpressionList) {
            WherePredicate.ValueExpr parenExpr =
                    parseParenthesedValueExpr((ParenthesedExpressionList<?>) expr, paramCounter);
            if (parenExpr != null) {
                return parenExpr;
            }
        }
        Object val = parseValue(expr);
        int paramIdx = val instanceof JdbcParameter ? paramCounter[0]++ : -1;
        return WherePredicate.ValueExpr.operand(val, paramIdx);
    }

    private WherePredicate.ValueExpr parseFunctionOrSpecialExpr(
            Expression expr, int[] paramCounter) throws SQLException {
        if (expr instanceof TrimFunction) {
            return parseTrimFunction((TrimFunction) expr, paramCounter);
        }
        if (expr instanceof CaseExpression) {
            return parseCaseExpression((CaseExpression) expr, paramCounter);
        }
        if (expr instanceof ExtractExpression) {
            return parseExtractExpression((ExtractExpression) expr, paramCounter);
        }
        if (expr instanceof CastExpression) {
            CastExpression cast = (CastExpression) expr;
            return WherePredicate.ValueExpr.cast(
                    parseValueExpr(cast.getLeftExpression(), paramCounter),
                    cast.getColDataType().getDataType());
        }
        if (expr instanceof Function) {
            return parseWhereFunction((Function) expr, paramCounter);
        }
        return null;
    }

    private WherePredicate.ValueExpr resolveHavingValueExpr(
            Expression expr, int[] paramCounter, HavingContext ctx) throws SQLException {
        if (resolveAggregateType(expr) != null) {
            HavingContext saved = activeHavingContext;
            activeHavingContext = null;
            AggregateItem item;
            try {
                item = parseSingleAggregate(new SelectItem<>((Function) expr), paramCounter);
            } finally {
                activeHavingContext = saved;
            }
            int aggIdx = ctx.aggregates.size();
            ctx.aggregates.add(item);
            return WherePredicate.ValueExpr.column("__agg_" + aggIdx);
        }
        Integer keyIdx = ctx.groupKeyMap.get(normalizeExprKey(expr));
        if (keyIdx != null) {
            return WherePredicate.ValueExpr.column("__key_" + keyIdx);
        }
        if (expr instanceof net.sf.jsqlparser.schema.Column) {
            throw new SQLException(
                    "HAVING column must appear in GROUP BY or be inside an aggregate: " + expr);
        }
        return null;
    }

    private WherePredicate.ValueExpr parseSignedValueExpr(SignedExpression signed, int[] paramCounter)
            throws SQLException {
        Expression inner = signed.getExpression();
        if (inner instanceof LongValue || inner instanceof DoubleValue) {
            return null;
        }
        WherePredicate.ValueExpr target = parseValueExpr(inner, paramCounter);
        return signed.getSign() == '-' ? WherePredicate.ValueExpr.negate(target) : target;
    }

    private WherePredicate.ValueExpr parseParenthesedValueExpr(
            ParenthesedExpressionList<?> paren, int[] paramCounter) throws SQLException {
        if (paren.size() == 1 && paren.get(0) != null) {
            return parseValueExpr(paren.get(0), paramCounter);
        }
        return null;
    }

    private WherePredicate.ValueExpr parseTrimFunction(TrimFunction trim, int[] paramCounter)
            throws SQLException {
        Expression inner = trim.getFromExpression();
        Expression chars = trim.getExpression();
        WherePredicate.TrimMode mode = toTrimMode(trim.getTrimSpecification());
        if (inner != null && chars != null) {
            return WherePredicate.ValueExpr.trimChars(
                    parseValueExpr(inner, paramCounter),
                    parseValueExpr(chars, paramCounter),
                    mode);
        }
        Expression target = inner != null ? inner : chars;
        if (target == null) {
            throw new SQLException("TRIM requires an argument: " + trim);
        }
        return WherePredicate.ValueExpr.trim(parseValueExpr(target, paramCounter), mode);
    }

    private WherePredicate.TrimMode toTrimMode(TrimFunction.TrimSpecification spec) {
        if (spec == TrimFunction.TrimSpecification.LEADING) {
            return WherePredicate.TrimMode.LEADING;
        }
        if (spec == TrimFunction.TrimSpecification.TRAILING) {
            return WherePredicate.TrimMode.TRAILING;
        }
        return WherePredicate.TrimMode.BOTH;
    }

    private static WherePredicate.ArithOp toArithOp(Expression expr) {
        if (expr instanceof Addition) {
            return WherePredicate.ArithOp.ADD;
        }
        if (expr instanceof Subtraction) {
            return WherePredicate.ArithOp.SUB;
        }
        if (expr instanceof Multiplication) {
            return WherePredicate.ArithOp.MUL;
        }
        if (expr instanceof Division) {
            return WherePredicate.ArithOp.DIV;
        }
        if (expr instanceof Modulo) {
            return WherePredicate.ArithOp.MOD;
        }
        return null;
    }

    private WherePredicate.ValueExpr parseWhereFunction(Function fn, int[] paramCounter)
            throws SQLException {
        String name = fn.getName() == null ? "" : fn.getName().toUpperCase(Locale.ROOT);
        ExpressionList<?> params =
                fn.getParameters() != null ? fn.getParameters() : fn.getNamedParameters();
        if (fn.isDistinct() || fn.isAllColumns() || params == null || params.isEmpty()) {
            throw new SQLException("Unsupported function call in WHERE clause: " + fn);
        }
        switch (name) {
            case "COALESCE":
                return parseCoalesceFunction(params, paramCounter);
            case "CONCAT":
                return parseConcatFunction(params, paramCounter);
            case "CONCAT_WS":
                return parseConcatWsFunction(fn, params, paramCounter);
            case "IFNULL":
                return parseIfNullFunction(fn, params, paramCounter);
            case "LEFT":
                return parseSliceEdgeFunction(fn, params, paramCounter, false);
            case "RIGHT":
                return parseSliceEdgeFunction(fn, params, paramCounter, true);
            case "NULLIF":
                return parseNullIfFunction(fn, params, paramCounter);
            case "REPLACE":
                return parseReplaceFunction(fn, params, paramCounter);
            case "ROUND":
                return parseRoundFunction(fn, params, paramCounter);
            case "SUBSTRING":
            case "SUBSTR":
                return parseSubstringFunction(fn, params, paramCounter);
            default:
                return parseExtendedOrSingleArgFunction(fn, name, params, paramCounter);
        }
    }

    private WherePredicate.ValueExpr parseExtendedOrSingleArgFunction(
            Function fn, String name, ExpressionList<?> params, int[] paramCounter)
            throws SQLException {
        switch (name) {
            case "GREATEST":
                return WherePredicate.ValueExpr.extreme(parseExprList(params, paramCounter), true);
            case "LEAST":
                return WherePredicate.ValueExpr.extreme(
                        parseExprList(params, paramCounter), false);
            case "MOD":
                requireExactArgs(fn, params, 2, "MOD");
                return WherePredicate.ValueExpr.arithmetic(
                        parseValueExpr(params.get(0), paramCounter),
                        WherePredicate.ArithOp.MOD,
                        parseValueExpr(params.get(1), paramCounter));
            case "POWER":
                requireExactArgs(fn, params, 2, "POWER");
                return WherePredicate.ValueExpr.power(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "REPEAT":
                requireExactArgs(fn, params, 2, "REPEAT");
                return WherePredicate.ValueExpr.repeat(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "LPAD":
                return parsePadFunction(fn, params, paramCounter, true);
            case "RPAD":
                return parsePadFunction(fn, params, paramCounter, false);
            case "INSTR":
                requireExactArgs(fn, params, 2, "INSTR");
                return WherePredicate.ValueExpr.instr(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "LOCATE":
            case "POSITION":
                requireExactArgs(fn, params, 2, name);
                return WherePredicate.ValueExpr.instr(
                        parseValueExpr(params.get(1), paramCounter),
                        parseValueExpr(params.get(0), paramCounter));
            case "DATE_FORMAT":
                requireExactArgs(fn, params, 2, "DATE_FORMAT");
                return WherePredicate.ValueExpr.dateFormat(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "SPLIT_PART":
                requireExactArgs(fn, params, THREE_ARGS, "SPLIT_PART");
                return WherePredicate.ValueExpr.splitPart(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter),
                        parseValueExpr(params.get(2), paramCounter));
            case "REGEXP_LIKE":
                requireExactArgs(fn, params, 2, "REGEXP_LIKE");
                return WherePredicate.ValueExpr.regexpLike(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "REGEXP_REPLACE":
                requireExactArgs(fn, params, THREE_ARGS, "REGEXP_REPLACE");
                return WherePredicate.ValueExpr.regexpReplace(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter),
                        parseValueExpr(params.get(2), paramCounter));
            case "DATE_TRUNC":
                requireExactArgs(fn, params, 2, "DATE_TRUNC");
                return WherePredicate.ValueExpr.dateTrunc(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "LOG":
                if (params.size() == 1) {
                    return WherePredicate.ValueExpr.log(
                            parseValueExpr(params.get(0), paramCounter), null);
                }
                requireExactArgs(fn, params, 2, "LOG");
                return WherePredicate.ValueExpr.log(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "DATEDIFF":
                requireExactArgs(fn, params, 2, "DATEDIFF");
                return WherePredicate.ValueExpr.dateDiff(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter));
            case "DATE_ADD":
                requireExactArgs(fn, params, 2, "DATE_ADD");
                return WherePredicate.ValueExpr.dateAdd(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter),
                        false);
            case "DATE_SUB":
                requireExactArgs(fn, params, 2, "DATE_SUB");
                return WherePredicate.ValueExpr.dateAdd(
                        parseValueExpr(params.get(0), paramCounter),
                        parseValueExpr(params.get(1), paramCounter),
                        true);
            default:
                return parseSingleArgFunction(fn, name, params, paramCounter);
        }
    }

    private static void requireExactArgs(
            Function fn, ExpressionList<?> params, int expected, String label)
            throws SQLException {
        if (params.size() != expected) {
            throw new SQLException(label + " requires exactly " + expected + " arguments: " + fn);
        }
    }

    private WherePredicate.ValueExpr parsePadFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter, boolean leftPad)
            throws SQLException {
        if (params.size() != 2 && params.size() != THREE_ARGS) {
            String label = leftPad ? "LPAD" : "RPAD";
            throw new SQLException(label + " requires 2 or 3 arguments: " + fn);
        }
        WherePredicate.ValueExpr text = parseValueExpr(params.get(0), paramCounter);
        WherePredicate.ValueExpr len = parseValueExpr(params.get(1), paramCounter);
        WherePredicate.ValueExpr pad =
                params.size() == THREE_ARGS ? parseValueExpr(params.get(2), paramCounter) : null;
        return WherePredicate.ValueExpr.pad(text, len, pad, leftPad);
    }

    private WherePredicate.ValueExpr parseSingleArgFunction(
            Function fn, String name, ExpressionList<?> params, int[] paramCounter)
            throws SQLException {
        if (params.size() != 1) {
            throw new SQLException("Unsupported function call in WHERE clause: " + fn);
        }
        WherePredicate.ValueExpr arg = parseValueExpr(params.get(0), paramCounter);
        switch (name) {
            case "UPPER":
                return WherePredicate.ValueExpr.upper(arg);
            case "LOWER":
                return WherePredicate.ValueExpr.lower(arg);
            case "LTRIM":
                return WherePredicate.ValueExpr.trim(arg, WherePredicate.TrimMode.LEADING);
            case "RTRIM":
                return WherePredicate.ValueExpr.trim(arg, WherePredicate.TrimMode.TRAILING);
            case "INITCAP":
                return WherePredicate.ValueExpr.initCap(arg);
            case "SPACE":
                return WherePredicate.ValueExpr.space(arg);
            case "ASCII":
                return WherePredicate.ValueExpr.ascii(arg);
            case "CHR":
                return WherePredicate.ValueExpr.chr(arg);
            case "LENGTH":
            case "CHAR_LENGTH":
                return WherePredicate.ValueExpr.length(arg);
            case "ABS":
                return WherePredicate.ValueExpr.abs(arg);
            case "CEIL":
            case "CEILING":
                return WherePredicate.ValueExpr.ceil(arg);
            case "FLOOR":
                return WherePredicate.ValueExpr.floor(arg);
            case "SQRT":
                return WherePredicate.ValueExpr.sqrt(arg);
            case "LN":
                return WherePredicate.ValueExpr.ln(arg);
            case "EXP":
                return WherePredicate.ValueExpr.exp(arg);
            case "SIGN":
                return WherePredicate.ValueExpr.sign(arg);
            case "REVERSE":
                return WherePredicate.ValueExpr.reverse(arg);
            case "YEAR":
                return WherePredicate.ValueExpr.datePart(arg, "YEAR");
            case "MONTH":
                return WherePredicate.ValueExpr.datePart(arg, "MONTH");
            case "DAY":
            case "DAYOFMONTH":
                return WherePredicate.ValueExpr.datePart(arg, "DAY");
            case "DAYOFWEEK":
                return WherePredicate.ValueExpr.dateCalendarPart(arg, true);
            case "DAYOFYEAR":
                return WherePredicate.ValueExpr.dateCalendarPart(arg, false);
            case "LAST_DAY":
                return WherePredicate.ValueExpr.lastDay(arg);
            default:
                throw new SQLException("Unsupported function in WHERE clause: " + fn.getName());
        }
    }

    private WherePredicate.ValueExpr parseConcatWsFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() < 2) {
            throw new SQLException("CONCAT_WS requires at least 2 arguments: " + fn);
        }
        WherePredicate.ValueExpr sep = parseValueExpr(params.get(0), paramCounter);
        List<WherePredicate.ValueExpr> values = new ArrayList<>(params.size() - 1);
        for (int i = 1; i < params.size(); i++) {
            values.add(parseValueExpr(params.get(i), paramCounter));
        }
        return WherePredicate.ValueExpr.concatWs(sep, values);
    }

    private WherePredicate.ValueExpr parseIfNullFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() != 2) {
            throw new SQLException("IFNULL requires exactly 2 arguments: " + fn);
        }
        return WherePredicate.ValueExpr.coalesce(parseExprList(params, paramCounter));
    }

    private WherePredicate.ValueExpr parseSliceEdgeFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter, boolean fromRight)
            throws SQLException {
        if (params.size() != 2) {
            String label = fromRight ? "RIGHT" : "LEFT";
            throw new SQLException(label + " requires exactly 2 arguments: " + fn);
        }
        return WherePredicate.ValueExpr.sliceEdge(
                parseValueExpr(params.get(0), paramCounter),
                parseValueExpr(params.get(1), paramCounter),
                fromRight);
    }

    private WherePredicate.ValueExpr parseRoundFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() != 1 && params.size() != 2) {
            throw new SQLException("ROUND requires 1 or 2 arguments: " + fn);
        }
        WherePredicate.ValueExpr val = parseValueExpr(params.get(0), paramCounter);
        WherePredicate.ValueExpr scale =
                params.size() == 2 ? parseValueExpr(params.get(1), paramCounter) : null;
        return WherePredicate.ValueExpr.round(val, scale);
    }

    private WherePredicate.ValueExpr parseCoalesceFunction(
            ExpressionList<?> params, int[] paramCounter) throws SQLException {
        return WherePredicate.ValueExpr.coalesce(parseExprList(params, paramCounter));
    }

    private WherePredicate.ValueExpr parseConcatFunction(
            ExpressionList<?> params, int[] paramCounter) throws SQLException {
        return WherePredicate.ValueExpr.concat(parseExprList(params, paramCounter));
    }

    private List<WherePredicate.ValueExpr> parseExprList(
            ExpressionList<?> params, int[] paramCounter) throws SQLException {
        List<WherePredicate.ValueExpr> args = new ArrayList<>(params.size());
        for (Expression expr : params) {
            args.add(parseValueExpr(expr, paramCounter));
        }
        return args;
    }

    private WherePredicate.ValueExpr parseReplaceFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() != THREE_ARGS) {
            throw new SQLException("REPLACE requires exactly 3 arguments: " + fn);
        }
        return WherePredicate.ValueExpr.replace(
                parseValueExpr(params.get(0), paramCounter),
                parseValueExpr(params.get(1), paramCounter),
                parseValueExpr(params.get(2), paramCounter));
    }

    private WherePredicate.ValueExpr parseCaseExpression(CaseExpression ce, int[] paramCounter)
            throws SQLException {
        Expression switchRaw = ce.getSwitchExpression();
        WherePredicate.ValueExpr switchExpr =
                switchRaw != null ? parseValueExpr(switchRaw, paramCounter) : null;
        List<WhenClause> clauses = ce.getWhenClauses();
        if (clauses == null || clauses.isEmpty()) {
            throw new SQLException("CASE expression requires at least one WHEN clause: " + ce);
        }
        List<WherePredicate> conditions = new ArrayList<>(clauses.size());
        List<WherePredicate.ValueExpr> results = new ArrayList<>(clauses.size());
        for (WhenClause wc : clauses) {
            WherePredicate cond = switchExpr != null
                    ? WherePredicate.comparison(
                            switchExpr,
                            WherePredicate.Op.EQ,
                            parseValueExpr(wc.getWhenExpression(), paramCounter))
                    : parseWhere(wc.getWhenExpression(), paramCounter);
            conditions.add(cond);
            results.add(parseValueExpr(wc.getThenExpression(), paramCounter));
        }
        WherePredicate.ValueExpr elseExpr = ce.getElseExpression() != null
                ? parseValueExpr(ce.getElseExpression(), paramCounter)
                : null;
        return WherePredicate.ValueExpr.searchedCase(conditions, results, elseExpr);
    }

    private WherePredicate.ValueExpr parseNullIfFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() != 2) {
            throw new SQLException("NULLIF requires exactly 2 arguments: " + fn);
        }
        return WherePredicate.ValueExpr.nullIf(
                parseValueExpr(params.get(0), paramCounter),
                parseValueExpr(params.get(1), paramCounter));
    }

    private WherePredicate.ValueExpr parseSubstringFunction(
            Function fn, ExpressionList<?> params, int[] paramCounter) throws SQLException {
        if (params.size() != 2 && params.size() != THREE_ARGS) {
            throw new SQLException("SUBSTRING requires 2 or 3 arguments: " + fn);
        }
        WherePredicate.ValueExpr text = parseValueExpr(params.get(0), paramCounter);
        WherePredicate.ValueExpr start = parseValueExpr(params.get(1), paramCounter);
        WherePredicate.ValueExpr len =
                params.size() == THREE_ARGS ? parseValueExpr(params.get(2), paramCounter) : null;
        return WherePredicate.ValueExpr.substring(text, start, len);
    }

    private WherePredicate.Op toComparisonOp(ComparisonOperator cmp) throws SQLException {
        if (cmp instanceof EqualsTo) {
            return WherePredicate.Op.EQ;
        }
        if (cmp instanceof NotEqualsTo) {
            return WherePredicate.Op.NEQ;
        }
        if (cmp instanceof MinorThan) {
            return WherePredicate.Op.LT;
        }
        if (cmp instanceof MinorThanEquals) {
            return WherePredicate.Op.LTE;
        }
        if (cmp instanceof GreaterThan) {
            return WherePredicate.Op.GT;
        }
        if (cmp instanceof GreaterThanEquals) {
            return WherePredicate.Op.GTE;
        }
        throw new SQLException("Unsupported comparison operator: " + cmp);
    }

    private List<AggregateItem> parseAggregates(
            List<SelectItem<?>> selectItems, int[] paramCounter) throws SQLException {
        if (selectItems == null || selectItems.isEmpty()) {
            return Collections.emptyList();
        }
        int aggregateCount = 0;
        for (SelectItem<?> item : selectItems) {
            if (resolveAggregateType(item.getExpression()) != null) {
                aggregateCount++;
            }
        }
        if (aggregateCount == 0) {
            return Collections.emptyList();
        }
        if (aggregateCount != selectItems.size()) {
            throw new SQLException(
                    "Mixing aggregate and non-aggregate SELECT expressions requires GROUP BY.");
        }
        List<AggregateItem> items = new ArrayList<>(selectItems.size());
        for (SelectItem<?> item : selectItems) {
            items.add(parseSingleAggregate(item, paramCounter));
        }
        return Collections.unmodifiableList(items);
    }

    private static AggregateItem.FunctionType resolveAggregateType(Expression expr) {
        if (!(expr instanceof Function)) {
            return null;
        }
        String name = ((Function) expr).getName();
        if (name == null) {
            return null;
        }
        switch (name.toUpperCase(Locale.ROOT)) {
            case "COUNT":
                return AggregateItem.FunctionType.COUNT;
            case "SUM":
                return AggregateItem.FunctionType.SUM;
            case "AVG":
                return AggregateItem.FunctionType.AVG;
            case "MIN":
                return AggregateItem.FunctionType.MIN;
            case "MAX":
                return AggregateItem.FunctionType.MAX;
            case "STRING_AGG":
            case "GROUP_CONCAT":
                return AggregateItem.FunctionType.STRING_AGG;
            default:
                return null;
        }
    }

    private AggregateItem parseSingleAggregate(SelectItem<?> item, int[] paramCounter)
            throws SQLException {
        Function fn = (Function) item.getExpression();
        AggregateItem.FunctionType type = resolveAggregateType(fn);
        boolean isDistinct = fn.isDistinct();
        String label = item.getAlias() != null
                ? prepareColumnIdentifier(item.getAlias().getName())
                : fn.toString();
        ExpressionList<?> params = fn.getParameters();
        if (isCountAll(fn, params)) {
            if (type != AggregateItem.FunctionType.COUNT) {
                throw new SQLException(type + "(*) is not supported.");
            }
            if (isDistinct) {
                throw new SQLException("COUNT(DISTINCT *) is not supported.");
            }
            return new AggregateItem(type, null, false, label);
        }
        if (type == AggregateItem.FunctionType.STRING_AGG) {
            return parseStringAggItem(fn, params, paramCounter, isDistinct, label);
        }
        if (params == null || params.size() != 1) {
            throw new SQLException("Unsupported " + type + " expression: " + fn);
        }
        return new AggregateItem(type, parseValueExpr(params.get(0), paramCounter), isDistinct, label);
    }

    private AggregateItem parseStringAggItem(
            Function fn,
            ExpressionList<?> params,
            int[] paramCounter,
            boolean isDistinct,
            String label)
            throws SQLException {
        String fnName = fn.getName() == null ? "" : fn.getName().toUpperCase(Locale.ROOT);
        boolean isGroupConcat = "GROUP_CONCAT".equals(fnName);
        int size = params == null ? 0 : params.size();
        boolean invalidArity = isGroupConcat ? size != 1 && size != 2 : size != 2;
        if (invalidArity) {
            throw new SQLException("Unsupported " + fnName + " expression: " + fn);
        }
        WherePredicate.ValueExpr valueExpr = parseValueExpr(params.get(0), paramCounter);
        WherePredicate.ValueExpr sepExpr = size == 2
                ? parseValueExpr(params.get(1), paramCounter)
                : WherePredicate.ValueExpr.operand(",", -1);
        return new AggregateItem(
                AggregateItem.FunctionType.STRING_AGG, valueExpr, sepExpr, isDistinct, label);
    }

    private static boolean isCountAll(Function fn, ExpressionList<?> params) {
        if (fn.isAllColumns()) {
            return true;
        }
        return params != null && params.size() == 1 && params.get(0) instanceof AllColumns;
    }

    private List<SelectColumn> parseSelectColumns(
            List<SelectItem<?>> selectItems, int[] paramCounter) throws SQLException {
        if (selectItems == null || selectItems.isEmpty()) {
            throw new SQLException("SELECT must specify '*' or one or more column names.");
        }
        if (selectItems.size() == 1 && selectItems.get(0).getExpression() instanceof AllColumns) {
            return Collections.emptyList();
        }
        List<SelectColumn> cols = new ArrayList<>(selectItems.size());
        for (SelectItem<?> item : selectItems) {
            Expression expr = item.getExpression();
            String alias = item.getAlias() != null
                    ? prepareColumnIdentifier(item.getAlias().getName())
                    : null;
            if (expr instanceof net.sf.jsqlparser.schema.Column) {
                String colName = prepareColumnIdentifier(
                        ((net.sf.jsqlparser.schema.Column) expr).getColumnName());
                cols.add(new SelectColumn(colName, alias));
            } else if (isSelectableValueExpr(expr)) {
                WherePredicate.ValueExpr valExpr = parseValueExpr(expr, paramCounter);
                String label = alias != null ? alias : expr.toString();
                cols.add(new SelectColumn(null, label, valExpr));
            } else {
                throw new SQLException("Unsupported SELECT expression: " + expr);
            }
        }
        return Collections.unmodifiableList(cols);
    }

    private WherePredicate.ValueExpr parseExtractExpression(
            ExtractExpression extract, int[] paramCounter) throws SQLException {
        String part = extract.getName() == null
                ? ""
                : extract.getName().trim().toUpperCase(Locale.ROOT);
        if (!"YEAR".equals(part) && !"MONTH".equals(part) && !"DAY".equals(part)) {
            throw new SQLException("Unsupported EXTRACT field: " + extract.getName());
        }
        return WherePredicate.ValueExpr.datePart(
                parseValueExpr(extract.getExpression(), paramCounter), part);
    }

    private static boolean isSelectableValueExpr(Expression expr) {
        return expr instanceof TrimFunction
                || expr instanceof Function
                || expr instanceof CaseExpression
                || expr instanceof ExtractExpression
                || expr instanceof CastExpression
                || toArithOp(expr) != null
                || expr instanceof SignedExpression
                || expr instanceof ParenthesedExpressionList
                || expr instanceof StringValue
                || expr instanceof DoubleValue
                || expr instanceof LongValue
                || expr instanceof BooleanValue
                || expr instanceof NullValue
                || expr instanceof DateValue
                || expr instanceof TimeValue
                || expr instanceof TimestampValue
                || expr instanceof DateTimeLiteralExpression
                || expr instanceof TimeKeyExpression
                || expr instanceof net.sf.jsqlparser.expression.JdbcParameter;
    }

    private List<OrderByItem> parseOrderBy(List<OrderByElement> elements, int[] paramCounter)
            throws SQLException {
        return mapOrderBy(
                elements,
                elem -> {
                    boolean asc = elem.isAsc();
                    OrderByItem.NullOrdering nullOrdering = toNullOrdering(elem.getNullOrdering());
                    Expression expr = elem.getExpression();
                    if (expr instanceof net.sf.jsqlparser.schema.Column) {
                        String raw = ((net.sf.jsqlparser.schema.Column) expr).getColumnName();
                        return new OrderByItem(prepareColumnIdentifier(raw), asc, nullOrdering);
                    }
                    if (expr instanceof LongValue) {
                        int idx = Math.toIntExact(((LongValue) expr).getValue());
                        if (idx <= 0) {
                            throw new SQLException("ORDER BY column index must be positive: " + idx);
                        }
                        return new OrderByItem(idx, asc, nullOrdering);
                    }
                    if (isOrderByValueExpr(expr)) {
                        return new OrderByItem(
                                parseValueExpr(expr, paramCounter), asc, nullOrdering);
                    }
                    throw new SQLException("Unsupported ORDER BY expression: " + expr);
                });
    }

    private static boolean isOrderByValueExpr(Expression expr) {
        return expr instanceof TrimFunction
                || expr instanceof Function
                || expr instanceof CaseExpression
                || toArithOp(expr) != null
                || expr instanceof SignedExpression
                || expr instanceof ParenthesedExpressionList;
    }

    private OrderByItem.NullOrdering toNullOrdering(OrderByElement.NullOrdering ordering) {
        if (ordering == OrderByElement.NullOrdering.NULLS_FIRST) {
            return OrderByItem.NullOrdering.NULLS_FIRST;
        }
        if (ordering == OrderByElement.NullOrdering.NULLS_LAST) {
            return OrderByItem.NullOrdering.NULLS_LAST;
        }
        return OrderByItem.NullOrdering.DEFAULT;
    }

    private String prepareTableIdentifier(String tableName) {
        String newName = truncateQuotes(tableName);
        return newName.substring(0, Math.min(MAX_SENSITIVE_SHEET_NAME_LEN, newName.length()))
                .trim();
    }

    private String prepareColumnIdentifier(String columnName) {
        return truncateQuotes(columnName);
    }

    private String truncateQuotes(String name) {
        return name.replaceAll("\"", "");
    }
}
