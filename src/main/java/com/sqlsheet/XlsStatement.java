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
package com.sqlsheet;

import com.sqlsheet.ods.OdsStreamingWriter;
import com.sqlsheet.parser.AggregateItem;
import com.sqlsheet.parser.AlterTableStatement;
import com.sqlsheet.parser.CreateTableStatement;
import com.sqlsheet.parser.DeleteStatement;
import com.sqlsheet.parser.DropTableStatement;
import com.sqlsheet.parser.GroupedSelectItem;
import com.sqlsheet.parser.InsertIntoStatement;
import com.sqlsheet.parser.MetadataQueryStatement;
import com.sqlsheet.parser.OrderByItem;
import com.sqlsheet.parser.ParsedStatement;
import com.sqlsheet.parser.SelectColumn;
import com.sqlsheet.parser.SelectStarStatement;
import com.sqlsheet.parser.TruncateTableStatement;
import com.sqlsheet.parser.UpdateStatement;
import com.sqlsheet.parser.WherePredicate;
import java.sql.Connection;
import java.sql.ResultSet;
import java.sql.ResultSetMetaData;
import java.sql.SQLException;
import java.sql.Types;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

/**
 * SqlSheet implementation of java.sql.Statement.
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public class XlsStatement extends AbstractXlsStatement {
    /** Default 1-based header row index for worksheet tables. */
    public static final int DEFAULT_HEADLINE = 1;
    /** Default 0-based first data column index for worksheet tables. */
    public static final int DEFAULT_FIRST_COL = 0;
    /** Pattern matching 1-based positional sheet references such as {@code sheet[1]}. */
    public static final Pattern SHEET_INDEX_PATTERN = Pattern.compile("(?i)^sheet\\[(\\d+)]$");

    private static final String COLUMN_ERROR_PREFIX = "Column '";
    private final XlsConnection connection;
    private final Map<String, XlsResultSet> sheet2rs = new HashMap<>();
    private final List<String> batchSqls = new ArrayList<>();

    /** Creates a statement bound to the given workbook connection. */
    public XlsStatement(XlsConnection c) {
        if (c == null) {
            throw new IllegalArgumentException();
        }
        this.connection = c;
    }

    /** Finds a sheet by case-insensitive name or 1-based {@code sheet[n]} reference. */
    public static Sheet getSheetNamed(Workbook wb, String name) throws SQLException {
        if (name == null || name.trim().isEmpty()) {
            throw new IllegalArgumentException();
        }

        String trimmedName = name.trim();
        Matcher matcher = SHEET_INDEX_PATTERN.matcher(trimmedName);
        if (matcher.matches()) {
            int i = Integer.parseInt(matcher.group(1));
            if (i < 0 || i >= wb.getNumberOfSheets()) {
                throw new SQLException("Sheet index out of bounds: " + i);
            }
            return wb.getSheetAt(i);
        }

        StringBuilder allSheetNames = new StringBuilder();
        int count = wb.getNumberOfSheets();
        for (int i = 0; i < count; i++) {
            String sheetName = wb.getSheetName(i);
            String quotedSheetName = "\"" + sheetName + "\"";
            allSheetNames.append(sheetName).append(",");
            if (sheetName == null) {
                continue;
            }
            if (sheetName.equalsIgnoreCase(name.trim())
                    || quotedSheetName.equalsIgnoreCase(name.trim())) {
                return wb.getSheetAt(i);
            }
        }

        String message = "No sheet named '" + name;
        if (count == 0) {
            message += " can be found. Are you sure of the Excel file path ?";
        } else {
            if (allSheetNames.length() > 2) {
                allSheetNames =
                        new StringBuilder(allSheetNames.substring(0, allSheetNames.length() - 1));
            }
            message += ". Only the following " + count + " sheets can be found (" + allSheetNames
                    + ")";
        }
        throw new SQLException(message);
    }

    @Override
    public Connection getConnection() throws SQLException {
        checkOpen();
        return connection;
    }

    /** Clears cached result sets after a connection rollback without throwing. */
    void invalidateCachedResultSets() {
        sheet2rs.clear();
    }

    @Override
    public void close() throws SQLException {
        closeCachedResultSets(sheet2rs);
    }

    @Override
    public boolean execute(String sql) throws SQLException {
        checkOpen();
        ParsedStatement parsed = parse(sql);
        if (parsed instanceof DropTableStatement) {
            doDropTable((DropTableStatement) parsed);
            setLastUpdateCount(0);
        } else if (parsed instanceof TruncateTableStatement) {
            doTruncateTable((TruncateTableStatement) parsed);
            setLastUpdateCount(0);
        } else if (parsed instanceof AlterTableStatement) {
            doAlterTable((AlterTableStatement) parsed);
            setLastUpdateCount(0);
        } else if (parsed instanceof UpdateStatement) {
            setLastUpdateCount(doUpdate((UpdateStatement) parsed, Collections.emptyList()));
        } else if (parsed instanceof DeleteStatement) {
            setLastUpdateCount(doDelete((DeleteStatement) parsed, Collections.emptyList()));
        } else if (parsed instanceof SelectStarStatement
                && ((SelectStarStatement) parsed).getIntoTable() != null) {
            setLastUpdateCount(
                    doSelectInto((SelectStarStatement) parsed, Collections.emptyList()));
        } else if (parsed instanceof InsertIntoStatement
                && ((InsertIntoStatement) parsed).getSelectSource() != null) {
            setLastUpdateCount(doInsertSelect((InsertIntoStatement) parsed));
        } else if (parsed instanceof CreateTableStatement
                && ((CreateTableStatement) parsed).getSelectSource() != null) {
            setLastUpdateCount(doCreateTableAsSelect((CreateTableStatement) parsed));
        } else {
            ResultSet resultSet = executeQuery(parsed);
            if (isCloseOnCompletion() && resultSet != null) {
                resultSet.close();
            }
            if (parsed instanceof InsertIntoStatement) {
                setLastUpdateCount(((InsertIntoStatement) parsed).getValueRows().size());
            } else if (parsed instanceof CreateTableStatement) {
                setLastUpdateCount(0);
            } else {
                setLastUpdateCount(-1);
            }
        }
        return true;
    }

    private ResultSet executeQuery(ParsedStatement parsed) throws SQLException {
        if (parsed instanceof MetadataQueryStatement) {
            if (connection.getOdsStreamingWriter() != null
                    || connection.getWorkBook() instanceof SXSSFWorkbook) {
                throw writeStreamingDisallowed("SHOW TABLES / DESCRIBE");
            }
            return executeMetadataQuery(connection, (MetadataQueryStatement) parsed);
        } else if (parsed instanceof SelectStarStatement) {
            SelectStarStatement sss = (SelectStarStatement) parsed;
            if (sss.getIntoTable() != null) {
                throw new SQLException(
                        "SELECT INTO must be executed via execute() or executeUpdate().");
            }
            return doSelect(sss);
        } else if (parsed instanceof InsertIntoStatement) {
            InsertIntoStatement insert = (InsertIntoStatement) parsed;
            if (insert.getSelectSource() != null) {
                throw new SQLException(
                        "INSERT ... SELECT must be executed via execute() or executeUpdate().");
            }
            return doInsert(insert);
        } else if (parsed instanceof CreateTableStatement) {
            CreateTableStatement cts = (CreateTableStatement) parsed;
            if (cts.getSelectSource() != null) {
                throw new SQLException(
                        "CREATE TABLE ... AS SELECT must be executed via execute() or executeUpdate().");
            }
            return doCreateTable(cts);
        } else if (parsed instanceof UpdateStatement || parsed instanceof DeleteStatement) {
            throw new SQLException("UPDATE and DELETE must be executed via executeUpdate().");
        } else if (parsed instanceof AlterTableStatement) {
            throw new SQLException("ALTER TABLE must be executed via execute() or executeUpdate().");
        } else if (parsed instanceof TruncateTableStatement) {
            throw new SQLException(
                    "TRUNCATE TABLE must be executed via execute() or executeUpdate().");
        } else {
            throw new IllegalStateException(parsed.getClass().getName());
        }
    }

    @Override
    public int executeUpdate(String sql) throws SQLException {
        checkOpen();
        ParsedStatement parsed = parse(sql);
        Integer nonQueryCount = executeNonQuery(parsed);
        if (nonQueryCount != null) {
            setLastUpdateCount(nonQueryCount);
            return nonQueryCount;
        }
        ResultSet rs = executeQuery(parsed);
        if (isCloseOnCompletion() && rs != null) {
            rs.close();
        }
        int count = parsed instanceof InsertIntoStatement
                ? ((InsertIntoStatement) parsed).getValueRows().size()
                : 1;
        setLastUpdateCount(count);
        return count;
    }

    private Integer executeNonQuery(ParsedStatement parsed) throws SQLException {
        if (parsed instanceof UpdateStatement) {
            return doUpdate((UpdateStatement) parsed, Collections.emptyList());
        }
        if (parsed instanceof DeleteStatement) {
            return doDelete((DeleteStatement) parsed, Collections.emptyList());
        }
        if (parsed instanceof DropTableStatement) {
            doDropTable((DropTableStatement) parsed);
            return 0;
        }
        if (parsed instanceof TruncateTableStatement) {
            doTruncateTable((TruncateTableStatement) parsed);
            return 0;
        }
        if (parsed instanceof AlterTableStatement) {
            doAlterTable((AlterTableStatement) parsed);
            return 0;
        }
        if (parsed instanceof SelectStarStatement
                && ((SelectStarStatement) parsed).getIntoTable() != null) {
            return doSelectInto((SelectStarStatement) parsed, Collections.emptyList());
        }
        if (parsed instanceof InsertIntoStatement
                && ((InsertIntoStatement) parsed).getSelectSource() != null) {
            return doInsertSelect((InsertIntoStatement) parsed);
        }
        if (parsed instanceof CreateTableStatement
                && ((CreateTableStatement) parsed).getSelectSource() != null) {
            return doCreateTableAsSelect((CreateTableStatement) parsed);
        }
        return null;
    }

    @Override
    public ResultSet executeQuery(String query) throws SQLException {
        checkOpen();
        ParsedStatement parsed = parse(query);
        return executeQuery(parsed);
    }

    private static SQLException writeStreamingDisallowed(String operation) {
        return new SQLException(
                operation + " is not allowed in writeStreaming mode.",
                XlsDriver.SQLSTATE_INVALID_PARAMETER);
    }

    private void doDropTable(DropTableStatement dropTableStatement) throws SQLException {
        connection.requireWritable();
        if (connection.getOdsStreamingWriter() != null) {
            throw writeStreamingDisallowed("DROP TABLE");
        }
        String tableName = dropTableStatement.getTable();
        int sheetIndexToRemove = connection.getWorkBook().getSheetIndex(tableName);
        if (sheetIndexToRemove < 0) {
            if (dropTableStatement.isIfExists()) {
                return;
            }
            throw new SQLException("No sheet named '" + tableName + "' found to drop.");
        }
        connection.setWriteRequired(true);
        connection.getWorkBook().removeSheetAt(sheetIndexToRemove);
        sheet2rs.remove(tableName.trim().toUpperCase(Locale.ROOT));
    }

    /** Executes a parsed {@code SELECT *} statement. */
    protected ResultSet doSelect(SelectStarStatement sss) throws SQLException {
        return doSelect(sss, Collections.emptyList());
    }

    /** Executes a parsed {@code SELECT *} statement with bound {@link java.sql.PreparedStatement} parameters. */
    protected ResultSet doSelect(SelectStarStatement sss, List<Object> params)
            throws SQLException {
        if (connection.getOdsStreamingWriter() != null) {
            throw writeStreamingDisallowed("SELECT");
        }
        if (sss.getTable() == null) {
            setLastUpdateCount(-1);
            SingleRowAggregateResultSet result = evaluateFromLessSelect(sss, params);
            result.setStatement(this);
            return result;
        }
        if (sss.isGroupedQuery()) {
            return executeGroupedSelect(sss, params);
        }
        if (sss.isCountQuery() || !sss.getAggregates().isEmpty()) {
            return executeAggregateSelect(sss, params);
        }
        XlsResultSet out = findOrCreateResultSetFor(sss.getTable());
        out.applyQuery(
                sss.getWhere(),
                params,
                sss.getOrderBy(),
                effectiveLimit(sss.getLimit()),
                sss.getOffset(),
                sss.isDistinct(),
                sss.getProjectedColumns());
        out.beforeFirst();
        setLastUpdateCount(-1);
        return ProjectedResultSet.wrapIfNeeded(out, sss.getProjectedColumns(), params);
    }

    private ResultSet executeAggregateSelect(SelectStarStatement sss, List<Object> params)
            throws SQLException {
        XlsResultSet out = prepareFilteredForAggregate(sss, params);
        List<AggregateItem> items = resolveAggregateItems(sss);
        SingleRowAggregateResultSet result = evaluateAggregates(out, items, params);
        result.setStatement(this);
        return result;
    }

    private XlsResultSet prepareFilteredForAggregate(SelectStarStatement sss, List<Object> params)
            throws SQLException {
        XlsResultSet out = findOrCreateResultSetFor(sss.getTable());
        out.applyQuery(
                sss.getWhere(),
                params,
                Collections.emptyList(),
                -1,
                0,
                false,
                Collections.emptyList());
        out.beforeFirst();
        setLastUpdateCount(-1);
        return out;
    }

    private ResultSet executeGroupedSelect(SelectStarStatement sss, List<Object> params)
            throws SQLException {
        XlsResultSet out = prepareFilteredForAggregate(sss, params);

        List<WherePredicate.ValueExpr> groupExprs = sss.getGroupBy();
        List<AggregateItem> aggItems = sss.getAggregates();
        ResultSetMetaData meta = out.getMetaData();
        int colCount = meta.getColumnCount();
        Map<String, Integer> colMap = new HashMap<>();
        for (WherePredicate.ValueExpr gExpr : groupExprs) {
            registerExprColumns(gExpr, meta, colCount, "GROUP BY", colMap);
        }
        for (AggregateItem item : aggItems) {
            registerExprColumns(item.getExpr(), meta, colCount, item.getType().name(), colMap);
            registerExprColumns(
                    item.getSeparatorExpr(), meta, colCount, item.getType().name(), colMap);
        }

        Map<GroupKey, AggregateAccumulator[]> groups =
                accumulateGroups(out, groupExprs, aggItems, colMap, params);
        if (groups.isEmpty() && groupExprs.isEmpty()) {
            groups.put(new GroupKey(new Object[0]), newAccumulators(aggItems));
        }

        List<GroupedSelectItem> selectItems = sss.getGroupedSelectItems();
        List<GroupedRow> matched = filterHavingAndProject(
                groups, aggItems, selectItems, sss.getHaving(), params);
        sortGroupedRows(matched, sss.getOrderBy(), selectItems);
        List<Object[]> finalRows = sliceGroupedRows(matched, sss.getOffset(), effectiveLimit(sss.getLimit()));

        GroupedAggregateResultSet rs = buildGroupedResultSet(selectItems, aggItems, finalRows);
        rs.setStatement(this);
        return rs;
    }

    private static GroupedAggregateResultSet buildGroupedResultSet(
            List<GroupedSelectItem> selectItems,
            List<AggregateItem> aggItems,
            List<Object[]> finalRows) {
        AggregateMetaArrays meta = new AggregateMetaArrays(selectItems.size());
        for (int i = 0; i < selectItems.size(); i++) {
            GroupedSelectItem item = selectItems.get(i);
            meta.labels[i] = item.getLabel();
            Object sample = findFirstNonNull(finalRows, i);
            AggregateItem.FunctionType fnType =
                    item.isAggregate() ? aggItems.get(item.getIndex()).getType() : null;
            assignAggregateColumnMeta(
                    fnType, sample, i, meta.sqlTypes, meta.typeNames, meta.classNames);
        }
        return new GroupedAggregateResultSet(
                meta.labels, finalRows, meta.sqlTypes, meta.typeNames, meta.classNames);
    }

    private static final class AggregateMetaArrays {
        private final String[] labels;
        private final int[] sqlTypes;
        private final String[] typeNames;
        private final String[] classNames;

        private AggregateMetaArrays(int size) {
            this.labels = new String[size];
            this.sqlTypes = new int[size];
            this.typeNames = new String[size];
            this.classNames = new String[size];
        }
    }

    private static AggregateAccumulator[] newAccumulators(List<AggregateItem> aggItems) {
        AggregateAccumulator[] accs = new AggregateAccumulator[aggItems.size()];
        for (int i = 0; i < aggItems.size(); i++) {
            accs[i] = new AggregateAccumulator(aggItems.get(i));
        }
        return accs;
    }

    private static Map<GroupKey, AggregateAccumulator[]> accumulateGroups(
            ResultSet rs,
            List<WherePredicate.ValueExpr> groupExprs,
            List<AggregateItem> aggItems,
            Map<String, Integer> colMap,
            List<Object> params)
            throws SQLException {
        Map<GroupKey, AggregateAccumulator[]> groups = new LinkedHashMap<>();
        WherePredicate.ColumnResolver resolver = col -> {
            try {
                return rs.getObject(colMap.get(col));
            } catch (SQLException e) {
                throw new IllegalStateException(e);
            }
        };
        try {
            while (rs.next()) {
                Object[] keyVals = new Object[groupExprs.size()];
                for (int i = 0; i < groupExprs.size(); i++) {
                    keyVals[i] = groupExprs.get(i).evaluate(resolver, params);
                }
                GroupKey key = new GroupKey(keyVals);
                AggregateAccumulator[] accs = groups.get(key);
                if (accs == null) {
                    accs = newAccumulators(aggItems);
                    groups.put(key, accs);
                }
                acceptAccumulators(accs, rs, colMap, params);
            }
        } catch (IllegalStateException e) {
            throw unwrapSqlException(e);
        }
        return groups;
    }

    private static void acceptAccumulators(
            AggregateAccumulator[] accs,
            ResultSet rs,
            Map<String, Integer> colMap,
            List<Object> params)
            throws SQLException {
        for (AggregateAccumulator acc : accs) {
            acc.accept(rs, colMap, params);
        }
    }

    private static SQLException unwrapSqlException(IllegalStateException e) {
        if (e.getCause() instanceof SQLException) {
            return (SQLException) e.getCause();
        }
        throw e;
    }

    private static List<GroupedRow> filterHavingAndProject(
            Map<GroupKey, AggregateAccumulator[]> groups,
            List<AggregateItem> aggItems,
            List<GroupedSelectItem> selectItems,
            WherePredicate having,
            List<Object> params)
            throws SQLException {
        List<GroupedRow> rows = new ArrayList<>();
        for (Map.Entry<GroupKey, AggregateAccumulator[]> entry : groups.entrySet()) {
            Object[] keyVals = entry.getKey().values;
            AggregateAccumulator[] accs = entry.getValue();
            Object[] aggVals = new Object[aggItems.size()];
            for (int i = 0; i < accs.length; i++) {
                aggVals[i] = accs[i].finish();
            }
            if (having != null) {
                WherePredicate.ColumnResolver havingResolver =
                        col -> resolveGroupSlot(col, keyVals, aggVals);
                if (!having.evaluate(havingResolver, params)) {
                    continue;
                }
            }
            Object[] outRow = new Object[selectItems.size()];
            for (int i = 0; i < selectItems.size(); i++) {
                GroupedSelectItem item = selectItems.get(i);
                outRow[i] = item.isAggregate() ? aggVals[item.getIndex()] : keyVals[item.getIndex()];
            }
            rows.add(new GroupedRow(keyVals, aggVals, outRow));
        }
        return rows;
    }

    private static Object resolveGroupSlot(String slot, Object[] keyVals, Object[] aggVals) {
        if (slot.startsWith("__key_")) {
            return keyVals[Integer.parseInt(slot.substring("__key_".length()))];
        }
        if (slot.startsWith("__agg_")) {
            return aggVals[Integer.parseInt(slot.substring("__agg_".length()))];
        }
        return null;
    }

    private static void sortGroupedRows(
            List<GroupedRow> rows,
            List<OrderByItem> orderBy,
            List<GroupedSelectItem> selectItems) {
        if (orderBy == null || orderBy.isEmpty()) {
            return;
        }
        rows.sort((a, b) -> {
            for (OrderByItem item : orderBy) {
                Object va = resolveGroupedOrderValue(a, item, selectItems);
                Object vb = resolveGroupedOrderValue(b, item, selectItems);
                if (va == null && vb == null) {
                    continue;
                }
                if (va == null) {
                    return item.isNullsFirst() ? -1 : 1;
                }
                if (vb == null) {
                    return item.isNullsFirst() ? 1 : -1;
                }
                int cmp = WherePredicate.compareValues(va, vb);
                if (cmp != 0) {
                    return item.isAscending() ? cmp : -cmp;
                }
            }
            return 0;
        });
    }

    private static Object resolveGroupedOrderValue(
            GroupedRow row, OrderByItem item, List<GroupedSelectItem> selectItems) {
        if (item.getColumnIndex() > 0) {
            return row.output[item.getColumnIndex() - 1];
        }
        String col = item.getColumn();
        if (col.startsWith("__key_") || col.startsWith("__agg_")) {
            return resolveGroupSlot(col, row.keyVals, row.aggVals);
        }
        for (int i = 0; i < selectItems.size(); i++) {
            if (selectItems.get(i).getLabel().equalsIgnoreCase(col)) {
                return row.output[i];
            }
        }
        return null;
    }

    private static List<Object[]> sliceGroupedRows(
            List<GroupedRow> rows, int offset, int limit) {
        int start = Math.min(Math.max(offset, 0), rows.size());
        int end = limit < 0 ? rows.size() : Math.min(start + limit, rows.size());
        List<Object[]> result = new ArrayList<>(Math.max(end - start, 0));
        for (int i = start; i < end; i++) {
            result.add(rows.get(i).output);
        }
        return result;
    }

    private static Object findFirstNonNull(List<Object[]> rows, int colIdx) {
        for (Object[] row : rows) {
            if (row[colIdx] != null) {
                return row[colIdx];
            }
        }
        return null;
    }

    private static final class GroupKey {
        private static final int HASH_MULTIPLIER = 31;
        private final Object[] values;
        private final int hash;

        private GroupKey(Object[] values) {
            this.values = values;
            int h = 1;
            for (Object v : values) {
                h = HASH_MULTIPLIER * h + normalizedHash(v);
            }
            this.hash = h;
        }

        private static int normalizedHash(Object v) {
            if (v == null) {
                return 0;
            }
            if (v instanceof Number) {
                return Double.valueOf(((Number) v).doubleValue()).hashCode();
            }
            return v.hashCode();
        }

        @Override
        public int hashCode() {
            return hash;
        }

        @Override
        public boolean equals(Object obj) {
            if (!(obj instanceof GroupKey)) {
                return false;
            }
            GroupKey other = (GroupKey) obj;
            if (values.length != other.values.length) {
                return false;
            }
            for (int i = 0; i < values.length; i++) {
                Object a = values[i];
                Object b = other.values[i];
                if (a == null && b == null) {
                    continue;
                }
                if (a == null || b == null || WherePredicate.compareValues(a, b) != 0) {
                    return false;
                }
            }
            return true;
        }
    }

    private static final class GroupedRow {
        private final Object[] keyVals;
        private final Object[] aggVals;
        private final Object[] output;

        private GroupedRow(Object[] keyVals, Object[] aggVals, Object[] output) {
            this.keyVals = keyVals;
            this.aggVals = aggVals;
            this.output = output;
        }
    }

    /** Resolves effective aggregate items, supporting legacy {@code SelectStarStatement} count mocks. */
    public static List<AggregateItem> resolveAggregateItems(SelectStarStatement sss) {
        List<AggregateItem> items = sss.getAggregates();
        if (!items.isEmpty()) {
            return items;
        }
        return List.of(new AggregateItem(
                AggregateItem.FunctionType.COUNT, sss.getCountExpr(), false, sss.getCountLabel()));
    }

    /** Counts rows in {@code rs}, counting only non-null evaluations when {@code countExpr} is set. */
    public static long countResultSetRows(
            ResultSet rs, WherePredicate.ValueExpr countExpr, List<Object> params)
            throws SQLException {
        AggregateItem item = new AggregateItem(
                AggregateItem.FunctionType.COUNT, countExpr, false, "COUNT(*)");
        try (SingleRowAggregateResultSet res = evaluateAggregates(rs, List.of(item), params)) {
            res.next();
            return res.getLong(1);
        }
    }

    /** Evaluates a {@code FROM}-less constant-expression {@code SELECT} into a single-row result set. */
    public static SingleRowAggregateResultSet evaluateFromLessSelect(
            SelectStarStatement sss, List<Object> params) throws SQLException {
        List<SelectColumn> cols = sss.getProjectedColumns();
        int n = cols.size();
        String[] labels = new String[n];
        Object[] values = new Object[n];
        int[] sqlTypes = new int[n];
        String[] typeNames = new String[n];
        String[] classNames = new String[n];
        for (int i = 0; i < n; i++) {
            SelectColumn col = cols.get(i);
            labels[i] = col.getLabel();
            values[i] = col.getExpression().evaluate(name -> null, params);
            assignAggregateColumnMeta(null, values[i], i, sqlTypes, typeNames, classNames);
        }
        return new SingleRowAggregateResultSet(labels, values, sqlTypes, typeNames, classNames);
    }

    /** Evaluates one or more single-row aggregates in a single pass over {@code rs}. */
    public static SingleRowAggregateResultSet evaluateAggregates(
            ResultSet rs, List<AggregateItem> items, List<Object> params) throws SQLException {
        ResultSetMetaData meta = rs.getMetaData();
        int colCount = meta.getColumnCount();
        Map<String, Integer> colMap = new HashMap<>();
        AggregateAccumulator[] accs = new AggregateAccumulator[items.size()];
        for (int i = 0; i < items.size(); i++) {
            AggregateItem item = items.get(i);
            registerExprColumns(item.getExpr(), meta, colCount, item.getType().name(), colMap);
            registerExprColumns(
                    item.getSeparatorExpr(), meta, colCount, item.getType().name(), colMap);
            accs[i] = new AggregateAccumulator(item);
        }
        try {
            while (rs.next()) {
                acceptAccumulators(accs, rs, colMap, params);
            }
        } catch (IllegalStateException e) {
            throw unwrapSqlException(e);
        }
        Object[] values = new Object[items.size()];
        for (int i = 0; i < items.size(); i++) {
            values[i] = accs[i].finish();
        }
        return buildAggregateResultSet(items, values);
    }

    private static void registerExprColumns(
            WherePredicate.ValueExpr expr,
            ResultSetMetaData meta,
            int colCount,
            String clause,
            Map<String, Integer> colMap)
            throws SQLException {
        if (expr == null) {
            return;
        }
        for (String ref : expr.getReferencedColumns()) {
            if (!colMap.containsKey(ref)) {
                colMap.put(
                        ref,
                        AbstractXlsResultSet.resolveClauseColumnIndex(meta, ref, colCount, clause));
            }
        }
    }

    private static SingleRowAggregateResultSet buildAggregateResultSet(
            List<AggregateItem> items, Object[] values) {
        AggregateMetaArrays meta = new AggregateMetaArrays(items.size());
        for (int i = 0; i < items.size(); i++) {
            AggregateItem item = items.get(i);
            meta.labels[i] = item.getLabel();
            assignAggregateColumnMeta(
                    item.getType(),
                    values[i],
                    i,
                    meta.sqlTypes,
                    meta.typeNames,
                    meta.classNames);
        }
        return new SingleRowAggregateResultSet(
                meta.labels, values, meta.sqlTypes, meta.typeNames, meta.classNames);
    }

    private static void assignAggregateColumnMeta(
            AggregateItem.FunctionType type,
            Object value,
            int idx,
            int[] sqlTypes,
            String[] typeNames,
            String[] classNames) {
        if (type == AggregateItem.FunctionType.COUNT) {
            sqlTypes[idx] = Types.BIGINT;
            typeNames[idx] = "BIGINT";
            classNames[idx] = Long.class.getName();
        } else if (type == AggregateItem.FunctionType.SUM
                || type == AggregateItem.FunctionType.AVG) {
            sqlTypes[idx] = Types.DOUBLE;
            typeNames[idx] = "DOUBLE";
            classNames[idx] = Double.class.getName();
        } else if (type == AggregateItem.FunctionType.STRING_AGG) {
            sqlTypes[idx] = Types.VARCHAR;
            typeNames[idx] = "VARCHAR";
            classNames[idx] = String.class.getName();
        } else if (value instanceof Number) {
            sqlTypes[idx] = Types.DOUBLE;
            typeNames[idx] = "DOUBLE";
            classNames[idx] = value.getClass().getName();
        } else if (value instanceof Boolean) {
            sqlTypes[idx] = Types.BOOLEAN;
            typeNames[idx] = "BOOLEAN";
            classNames[idx] = Boolean.class.getName();
        } else if (value instanceof java.sql.Date) {
            sqlTypes[idx] = Types.DATE;
            typeNames[idx] = "DATE";
            classNames[idx] = java.sql.Date.class.getName();
        } else {
            sqlTypes[idx] = Types.VARCHAR;
            typeNames[idx] = "VARCHAR";
            classNames[idx] = value != null ? value.getClass().getName() : String.class.getName();
        }
    }

    private static final class AggregateAccumulator {
        private final AggregateItem item;
        private long count;
        private double sum;
        private Object extreme;
        private StringBuilder joined;
        private String separator;
        private boolean nullSeparator;
        private final Set<Object> seen;

        private AggregateAccumulator(AggregateItem item) {
            this.item = item;
            this.seen = item.isDistinct() ? new HashSet<>() : null;
        }

        private void accept(ResultSet rs, Map<String, Integer> colMap, List<Object> params)
                throws SQLException {
            if (item.getExpr() == null) {
                count++;
                return;
            }
            WherePredicate.ColumnResolver resolver = col -> {
                try {
                    return rs.getObject(colMap.get(col));
                } catch (SQLException e) {
                    throw new IllegalStateException(e);
                }
            };
            Object val = item.getExpr().evaluate(resolver, params);
            if (val == null) {
                return;
            }
            switch (item.getType()) {
                case COUNT:
                    if (seen == null || seen.add(val)) {
                        count++;
                    }
                    break;
                case SUM:
                case AVG:
                    if (!(val instanceof Number)) {
                        throw new SQLException(
                                item.getType() + " requires numeric values, found: " + val);
                    }
                    double num = ((Number) val).doubleValue();
                    if (seen != null && !seen.add(Double.valueOf(num))) {
                        break;
                    }
                    sum += num;
                    count++;
                    break;
                case STRING_AGG:
                    appendJoinedValue(val, resolver, params);
                    break;
                case MIN:
                    if (extreme == null || WherePredicate.compareValues(val, extreme) < 0) {
                        extreme = val;
                    }
                    break;
                case MAX:
                default:
                    if (extreme == null || WherePredicate.compareValues(val, extreme) > 0) {
                        extreme = val;
                    }
                    break;
            }
        }

        private void appendJoinedValue(
                Object val, WherePredicate.ColumnResolver resolver, List<Object> params)
                throws SQLException {
            if (nullSeparator) {
                return;
            }
            if (separator == null) {
                Object sepVal = item.getSeparatorExpr().evaluate(resolver, params);
                if (sepVal == null) {
                    nullSeparator = true;
                    return;
                }
                separator = String.valueOf(sepVal);
            }
            String text = String.valueOf(val);
            if (seen != null && !seen.add(text)) {
                return;
            }
            if (joined == null) {
                joined = new StringBuilder(text);
            } else {
                joined.append(separator).append(text);
            }
        }

        private Object finish() {
            switch (item.getType()) {
                case COUNT:
                    return count;
                case SUM:
                    return count == 0 ? null : sum;
                case AVG:
                    return count == 0 ? null : sum / count;
                case STRING_AGG:
                    return nullSeparator || joined == null ? null : joined.toString();
                case MIN:
                case MAX:
                default:
                    return extreme;
            }
        }
    }

    @FunctionalInterface
    private interface OdsIoAction {
        void run() throws java.io.IOException;
    }

    private static ResultSet runOdsWrite(OdsIoAction action) throws SQLException {
        try {
            action.run();
            return null;
        } catch (java.io.IOException e) {
            throw XlsResultSet.wrapped(e);
        }
    }

    /** Executes a parsed {@code SELECT ... INTO <new_table>} statement and returns inserted row count. */
    protected int doSelectInto(SelectStarStatement sss, List<Object> params) throws SQLException {
        return populateNewTableFromSelect(
                sss.getIntoTable().replace("\"", ""), sss, params, "SELECT INTO", false);
    }

    private int doCreateTableAsSelect(CreateTableStatement cts) throws SQLException {
        String targetName = cts.getTable().replace("\"", "");
        return populateNewTableFromSelect(
                targetName,
                cts.getSelectSource(),
                Collections.emptyList(),
                "CREATE TABLE ... AS SELECT",
                cts.isIfNotExists());
    }

    private int populateNewTableFromSelect(
            String targetName,
            SelectStarStatement source,
            List<Object> params,
            String operationLabel,
            boolean ifNotExists)
            throws SQLException {
        connection.requireWritable();
        if (connection.getOdsStreamingWriter() != null
                || connection.getWorkBook() instanceof SXSSFWorkbook) {
            throw writeStreamingDisallowed(operationLabel);
        }
        Workbook wb = connection.getWorkBook();
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            if (wb.getSheetName(i).equalsIgnoreCase(targetName)) {
                if (ifNotExists) {
                    return 0;
                }
                throw new SQLException("Table '" + targetName + "' already exists.");
            }
        }
        List<String> headers = new ArrayList<>();
        List<List<Object>> rows = new ArrayList<>();
        try (ResultSet rs = doSelect(source, params)) {
            ResultSetMetaData meta = rs.getMetaData();
            int colCount = meta.getColumnCount();
            for (int c = 1; c <= colCount; c++) {
                String label = meta.getColumnLabel(c);
                headers.add(label != null && !label.isEmpty() ? label : meta.getColumnName(c));
            }
            while (rs.next()) {
                List<Object> row = new ArrayList<>(colCount);
                for (int c = 1; c <= colCount; c++) {
                    row.add(rs.getObject(c));
                }
                rows.add(row);
            }
        }
        connection.setWriteRequired(true);
        Sheet newSheet = wb.createSheet(targetName);
        Row headerRow = newSheet.createRow(0);
        for (int c = 0; c < headers.size(); c++) {
            headerRow.createCell(c).setCellValue(headers.get(c));
        }
        sheet2rs.remove(targetName.trim().toUpperCase(Locale.ROOT));
        XlsResultSet targetRs = findOrCreateResultSetFor(targetName);
        for (List<Object> rowValues : rows) {
            targetRs.moveToInsertRow();
            for (int c = 0; c < rowValues.size(); c++) {
                targetRs.updateObject(c + 1, rowValues.get(c));
            }
        }
        return rows.size();
    }

    /** Executes a parsed {@code CREATE TABLE} statement. */
    protected ResultSet doCreateTable(CreateTableStatement cts) throws SQLException {
        connection.requireWritable();
        String tableName = cts.getTable().replace("\"", "");
        OdsStreamingWriter odsWriter = connection.getOdsStreamingWriter();
        if (odsWriter != null) {
            connection.setWriteRequired(true);
            return runOdsWrite(() -> odsWriter.createTable(tableName, cts.getColumns()));
        }
        if (cts.isIfNotExists() && connection.getWorkBook().getSheetIndex(tableName) >= 0) {
            return findOrCreateResultSetFor(cts.getTable());
        }
        connection.setWriteRequired(true);
        Sheet newSheet = connection.getWorkBook().createSheet(tableName);
        Row row = newSheet.createRow(0);
        for (short i = 0; i < cts.getColumns().size(); i++) {
            Cell cell = row.createCell(i);
            cell.setCellValue(cts.getColumns().get(i));
        }
        return findOrCreateResultSetFor(cts.getTable()); // REVIEW
    }

    private int doInsertSelect(InsertIntoStatement insert) throws SQLException {
        connection.requireWritable();
        if (connection.getOdsStreamingWriter() != null
                || connection.getWorkBook() instanceof SXSSFWorkbook) {
            throw writeStreamingDisallowed("INSERT ... SELECT");
        }
        List<List<Object>> rows = new ArrayList<>();
        int sourceCols;
        try (ResultSet rs = doSelect(insert.getSelectSource())) {
            sourceCols = rs.getMetaData().getColumnCount();
            while (rs.next()) {
                List<Object> row = new ArrayList<>(sourceCols);
                for (int c = 1; c <= sourceCols; c++) {
                    row.add(rs.getObject(c));
                }
                rows.add(row);
            }
        }
        XlsResultSet targetRs = findOrCreateResultSetFor(insert.getTable());
        List<String> targetCols = insert.getColumns();
        int[] targetIndices;
        if (targetCols.isEmpty()) {
            int expectedCols = targetRs.getMetaData().getColumnCount();
            if (sourceCols != expectedCols) {
                throw insertCountMismatch(expectedCols, sourceCols);
            }
            targetIndices = new int[sourceCols];
            for (int i = 0; i < sourceCols; i++) {
                targetIndices[i] = i + 1;
            }
        } else {
            if (sourceCols != targetCols.size()) {
                throw insertCountMismatch(targetCols.size(), sourceCols);
            }
            targetIndices = new int[targetCols.size()];
            for (int i = 0; i < targetCols.size(); i++) {
                targetIndices[i] = targetRs.getSheetColumnNamed(targetCols.get(i)) + 1;
            }
        }
        connection.setWriteRequired(true);
        for (List<Object> rowValues : rows) {
            targetRs.moveToInsertRow();
            for (int i = 0; i < rowValues.size(); i++) {
                targetRs.updateObject(targetIndices[i], rowValues.get(i));
            }
        }
        return rows.size();
    }

    /** Executes a parsed {@code INSERT INTO} statement (single-row or multi-row). */
    protected ResultSet doInsert(InsertIntoStatement insert) throws SQLException {
        connection.requireWritable();
        connection.setWriteRequired(true);
        OdsStreamingWriter odsWriter = connection.getOdsStreamingWriter();
        List<List<Object>> rows = insert.getValueRows();
        List<String> cols = insert.getColumns();
        if (odsWriter != null) {
            int expectedOdsCols = cols.isEmpty() ? odsWriter.getActiveColumnCount() : cols.size();
            for (List<Object> rowValues : rows) {
                if (expectedOdsCols >= 0 && rowValues.size() != expectedOdsCols) {
                    throw insertCountMismatch(expectedOdsCols, rowValues.size());
                }
            }
            return runOdsWrite(() -> {
                for (List<Object> rowValues : rows) {
                    odsWriter.appendRow(rowValues);
                }
            });
        }
        XlsResultSet rs = findOrCreateResultSetFor(insert.getTable());
        int expectedCols = cols.isEmpty() ? rs.getMetaData().getColumnCount() : cols.size();
        for (List<Object> rowValues : rows) {
            if (rowValues.size() != expectedCols) {
                throw insertCountMismatch(expectedCols, rowValues.size());
            }
            rs.moveToInsertRow();
            for (int i = 0; i < expectedCols; i++) {
                rs.updateObject(i + 1, rowValues.get(i));
            }
        }
        return rs;
    }

    private static SQLException insertCountMismatch(int expected, int actual) {
        return new SQLException(
                "INSERT column/value count mismatch: expected " + expected + ", got " + actual);
    }

    @Override
    public void addBatch(String sql) throws SQLException {
        checkOpen();
        if (sql == null) {
            throw new IllegalArgumentException("SQL must not be null");
        }
        batchSqls.add(sql);
    }

    @Override
    public void clearBatch() throws SQLException {
        checkOpen();
        batchSqls.clear();
    }

    @Override
    public int[] executeBatch() throws SQLException {
        checkOpen();
        List<String> toExecute = new ArrayList<>(batchSqls);
        batchSqls.clear();
        int[] results = new int[toExecute.size()];
        for (int i = 0; i < toExecute.size(); i++) {
            results[i] = executeUpdate(toExecute.get(i));
        }
        return results;
    }

    private void requireRowMutationSupport() throws SQLException {
        connection.requireWritable();
        if (connection.getOdsStreamingWriter() != null
                || connection.getWorkBook() instanceof SXSSFWorkbook) {
            throw writeStreamingDisallowed("Row/schema mutation");
        }
        connection.setWriteRequired(true);
    }

    /** Resolves result set metadata for a {@code SELECT} statement without executing a full fetch. */
    protected ResultSetMetaData resolveSelectMetaData(SelectStarStatement sss) throws SQLException {
        if (connection.getOdsStreamingWriter() != null) {
            throw writeStreamingDisallowed("SELECT metadata");
        }
        if (sss.getTable() == null) {
            return evaluateFromLessSelect(sss, Collections.emptyList()).getMetaData();
        }
        if (sss.isCountQuery() || !sss.getAggregates().isEmpty()) {
            List<AggregateItem> items = resolveAggregateItems(sss);
            return buildAggregateResultSet(items, new Object[items.size()]).getMetaData();
        }
        XlsResultSet base = findOrCreateResultSetFor(sss.getTable());
        return ProjectedResultSet.wrapIfNeeded(base, sss.getProjectedColumns()).getMetaData();
    }

    /** Executes a parsed {@code TRUNCATE TABLE} statement, keeping only the header row. */
    protected void doTruncateTable(TruncateTableStatement truncate) throws SQLException {
        requireRowMutationSupport();
        String tableName = truncate.getTable().replace("\"", "");
        Sheet sheet = getSheetNamed(connection.getWorkBook(), tableName);
        int headline = connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE);
        for (int r = sheet.getLastRowNum(); r >= headline; r--) {
            Row row = sheet.getRow(r);
            if (row != null) {
                sheet.removeRow(row);
            }
        }
        sheet2rs.remove(tableName.trim().toUpperCase(Locale.ROOT));
    }

    /** Executes a parsed {@code ALTER TABLE} statement ({@code ADD}, {@code DROP}, {@code RENAME COLUMN/TO}). */
    protected void doAlterTable(AlterTableStatement alter) throws SQLException {
        requireRowMutationSupport();
        String tableName = alter.getTable().replace("\"", "");
        Sheet sheet = resolveAlterTargetSheet(tableName, alter.isIfExists());
        if (sheet == null) {
            return;
        }
        if (alter.getOperation() == AlterTableStatement.Operation.RENAME_TABLE) {
            applyAlterRenameTable(sheet, alter, tableName);
            return;
        }
        int headline = connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE);
        int firstCol = connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL);
        Row headerRow = sheet.getRow(headline - 1);
        if (headerRow == null) {
            throw new SQLException("No header row in sheet");
        }
        switch (alter.getOperation()) {
            case DROP:
                applyAlterDropColumn(sheet, headerRow, headline, firstCol, alter, tableName);
                break;
            case RENAME_COLUMN:
                applyAlterRenameColumn(headerRow, firstCol, alter, tableName);
                break;
            case ADD:
            default:
                applyAlterAddColumns(headerRow, firstCol, alter, tableName);
                break;
        }
        sheet2rs.remove(tableName.trim().toUpperCase(Locale.ROOT));
    }

    private void applyAlterRenameTable(
            Sheet sheet, AlterTableStatement alter, String oldTableName) throws SQLException {
        String newName = alter.getNewTable().replace("\"", "");
        Workbook wb = connection.getWorkBook();
        int oldIdx = wb.getSheetIndex(sheet);
        for (int i = 0; i < wb.getNumberOfSheets(); i++) {
            if (i != oldIdx && wb.getSheetName(i).equalsIgnoreCase(newName)) {
                throw new SQLException("Table '" + newName + "' already exists.");
            }
        }
        try {
            wb.setSheetName(oldIdx, newName);
        } catch (IllegalArgumentException e) {
            throw new SQLException("Invalid table name: " + newName, e);
        }
        sheet2rs.remove(oldTableName.trim().toUpperCase(Locale.ROOT));
        sheet2rs.remove(newName.trim().toUpperCase(Locale.ROOT));
    }

    private void applyAlterAddColumns(
            Row headerRow, int firstCol, AlterTableStatement alter, String tableName)
            throws SQLException {
        Set<String> existing = collectHeaderNames(headerRow, firstCol);
        List<String> columns = alter.getColumns();
        List<String> toAdd = new ArrayList<>(columns.size());
        for (int i = 0; i < columns.size(); i++) {
            String col = columns.get(i);
            String normalized = col.trim().toUpperCase(Locale.ROOT);
            if (!existing.add(normalized)) {
                if (alter.isColumnIfNotExists(i)) {
                    continue;
                }
                throw new SQLException(
                        COLUMN_ERROR_PREFIX + col + "' already exists in table '" + tableName + "'.");
            }
            toAdd.add(col);
        }
        int nextCol = headerRow.getLastCellNum() < firstCol ? firstCol : headerRow.getLastCellNum();
        for (String col : toAdd) {
            Cell cell = headerRow.createCell(nextCol++);
            cell.setCellValue(col);
        }
    }

    private void applyAlterDropColumn(
            Sheet sheet,
            Row headerRow,
            int headline,
            int firstCol,
            AlterTableStatement alter,
            String tableName)
            throws SQLException {
        List<String> columns = alter.getColumns();
        List<String> validated = new ArrayList<>(columns.size());
        for (int i = 0; i < columns.size(); i++) {
            String target = columns.get(i);
            int colIdx = findHeaderColumnIndex(headerRow, firstCol, target);
            if (colIdx < 0) {
                if (alter.isColumnIfExists(i)) {
                    continue;
                }
                throw new SQLException(
                        COLUMN_ERROR_PREFIX + target + "' does not exist in table '" + tableName + "'.");
            }
            validated.add(target);
        }
        for (String target : validated) {
            int colIdx = findHeaderColumnIndex(headerRow, firstCol, target);
            if (colIdx < 0) {
                continue;
            }
            shiftRowCellLeft(headerRow, colIdx);
            for (int r = headline; r <= sheet.getLastRowNum(); r++) {
                Row row = sheet.getRow(r);
                if (row != null) {
                    shiftRowCellLeft(row, colIdx);
                }
            }
        }
    }

    private void applyAlterRenameColumn(
            Row headerRow, int firstCol, AlterTableStatement alter, String tableName)
            throws SQLException {
        String oldName = alter.getOldColumn();
        String newName = alter.getNewColumn();
        int oldIdx = findHeaderColumnIndex(headerRow, firstCol, oldName);
        if (oldIdx < 0) {
            throw new SQLException(
                    COLUMN_ERROR_PREFIX + oldName + "' does not exist in table '" + tableName + "'.");
        }
        int conflictIdx = findHeaderColumnIndex(headerRow, firstCol, newName);
        if (conflictIdx >= 0 && conflictIdx != oldIdx) {
            throw new SQLException(
                    COLUMN_ERROR_PREFIX + newName + "' already exists in table '" + tableName + "'.");
        }
        headerRow.getCell(oldIdx).setCellValue(newName);
    }

    private static int findHeaderColumnIndex(Row headerRow, int firstCol, String target) {
        DataFormatter formatter = new DataFormatter(Locale.ROOT);
        String needle = target.trim();
        for (int c = firstCol; c < headerRow.getLastCellNum(); c++) {
            Cell cell = headerRow.getCell(c);
            if (cell != null && formatter.formatCellValue(cell).trim().equalsIgnoreCase(needle)) {
                return c;
            }
        }
        return -1;
    }

    private static void shiftRowCellLeft(Row row, int removeCol) {
        int lastCell = row.getLastCellNum();
        if (lastCell <= removeCol) {
            return;
        }
        for (int c = removeCol; c < lastCell - 1; c++) {
            Cell src = row.getCell(c + 1);
            if (src == null) {
                Cell dst = row.getCell(c);
                if (dst != null) {
                    row.removeCell(dst);
                }
            } else {
                copyCellContents(src, row.getCell(c) != null ? row.getCell(c) : row.createCell(c));
            }
        }
        Cell tail = row.getCell(lastCell - 1);
        if (tail != null) {
            row.removeCell(tail);
        }
    }

    private static void copyCellContents(Cell src, Cell dst) {
        dst.setCellStyle(src.getCellStyle());
        switch (src.getCellType()) {
            case STRING:
                dst.setCellValue(src.getStringCellValue());
                break;
            case NUMERIC:
                dst.setCellValue(src.getNumericCellValue());
                break;
            case BOOLEAN:
                dst.setCellValue(src.getBooleanCellValue());
                break;
            case FORMULA:
                dst.setCellFormula(src.getCellFormula());
                break;
            case ERROR:
                dst.setCellErrorValue(src.getErrorCellValue());
                break;
            case BLANK:
            default:
                dst.setBlank();
                break;
        }
    }

    private Sheet resolveAlterTargetSheet(String tableName, boolean ifExists) throws SQLException {
        Workbook wb = connection.getWorkBook();
        if (ifExists) {
            for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                String name = wb.getSheetName(i);
                if (name != null && name.equalsIgnoreCase(tableName.trim())) {
                    return wb.getSheetAt(i);
                }
            }
            return null;
        }
        return getSheetNamed(wb, tableName);
    }

    private static Set<String> collectHeaderNames(Row headerRow, int firstCol) {
        DataFormatter formatter = new DataFormatter(Locale.ROOT);
        Set<String> names = new HashSet<>();
        for (int c = firstCol; c < headerRow.getLastCellNum(); c++) {
            String val = formatter.formatCellValue(headerRow.getCell(c));
            if (!val.isEmpty()) {
                names.add(val.trim().toUpperCase(Locale.ROOT));
            }
        }
        return names;
    }

    /** Executes a parsed {@code UPDATE} statement and returns the affected row count. */
    protected int doUpdate(UpdateStatement update, List<Object> params) throws SQLException {
        requireRowMutationSupport();
        XlsResultSet rs = findOrCreateResultSetFor(update.getTable());
        int count = rs.updateRows(
                update.getColumns(),
                update.getValues(),
                update.getValueParamIndices(),
                update.getWhere(),
                params);
        sheet2rs.remove(update.getTable());
        return count;
    }

    /** Executes a parsed {@code DELETE} statement and returns the deleted row count. */
    protected int doDelete(DeleteStatement delete, List<Object> params) throws SQLException {
        requireRowMutationSupport();
        XlsResultSet rs = findOrCreateResultSetFor(delete.getTable());
        int count = rs.deleteRows(delete.getWhere(), params);
        sheet2rs.remove(delete.getTable());
        return count;
    }

    private XlsResultSet findOrCreateResultSetFor(String tableName) throws SQLException {
        return getOrCreateResultSet(
                sheet2rs,
                connection.getWorkBook(),
                tableName,
                connection.getInt(XlsDriver.HEADLINE, DEFAULT_HEADLINE),
                connection.getInt(XlsDriver.FIRST_COL, DEFAULT_FIRST_COL),
                (sheet, headline, firstCol) -> new XlsResultSet(connection.getWorkBook(), sheet,
                        headline, firstCol));
    }

    @Override
    public int getResultSetConcurrency() throws SQLException {
        return ResultSet.CONCUR_READ_ONLY;
    }

    @Override
    public int getResultSetType() throws SQLException {
        return ResultSet.TYPE_FORWARD_ONLY;
    }

    @Override
    public int getResultSetHoldability() throws SQLException {
        return ResultSet.CLOSE_CURSORS_AT_COMMIT;
    }
}
