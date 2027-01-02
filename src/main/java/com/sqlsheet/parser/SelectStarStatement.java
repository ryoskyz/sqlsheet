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
 * Handle on a parsed SQL statement of the form SELECT * FROM xxx.
 *
 * @author <a href='http://www.pcal.net'>pcal</a>
 * @author <a href='http://code.google.com/p/sqlsheet'>sqlsheet</a>
 */
public interface SelectStarStatement extends ParsedStatement {

    /** Returns the target table name to query. */
    String getTable();

    /** Returns the parsed {@code ORDER BY} items, or an empty list when unordered. */
    default List<OrderByItem> getOrderBy() {
        return Collections.emptyList();
    }

    /** Returns the parsed {@code WHERE} predicate, or {@code null} when unfiltered. */
    default WherePredicate getWhere() {
        return null;
    }

    /** Returns the maximum number of rows to return, or {@code -1} when unlimited. */
    default int getLimit() {
        return -1;
    }

    /** Returns the number of matching rows to skip before returning results. */
    default int getOffset() {
        return 0;
    }

    /** Returns the projected columns and optional aliases, or an empty list for {@code SELECT *}. */
    default List<SelectColumn> getProjectedColumns() {
        return Collections.emptyList();
    }

    /** Returns {@code true} when {@code SELECT DISTINCT} was specified. */
    default boolean isDistinct() {
        return false;
    }

    /** Returns {@code true} for a simple single-table {@code SELECT COUNT(*|expr)} query. */
    default boolean isCountQuery() {
        return false;
    }

    /** Returns the counted value expression, or {@code null} for {@code COUNT(*)}. */
    default WherePredicate.ValueExpr getCountExpr() {
        return null;
    }

    /** Returns the output column label for a {@code COUNT} query. */
    default String getCountLabel() {
        return "COUNT(*)";
    }

    /** Returns parsed aggregate projections, or an empty list for non-aggregate queries. */
    default List<AggregateItem> getAggregates() {
        return Collections.emptyList();
    }

    /** Returns the target table name for {@code SELECT ... INTO}, or {@code null}. */
    default String getIntoTable() {
        return null;
    }

    /** Returns parsed {@code GROUP BY} expressions, or an empty list when ungrouped. */
    default List<WherePredicate.ValueExpr> getGroupBy() {
        return Collections.emptyList();
    }

    /** Returns the parsed {@code HAVING} predicate referencing {@code __key_*} / {@code __agg_*}, or {@code null}. */
    default WherePredicate getHaving() {
        return null;
    }

    /** Returns output column descriptors for a {@code GROUP BY} / {@code HAVING} query. */
    default List<GroupedSelectItem> getGroupedSelectItems() {
        return Collections.emptyList();
    }

    /** Returns {@code true} when {@code GROUP BY} or {@code HAVING} is present. */
    default boolean isGroupedQuery() {
        return !getGroupBy().isEmpty() || getHaving() != null;
    }
}
