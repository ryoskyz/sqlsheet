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

/**
 * Output column descriptor for a {@code GROUP BY} / {@code HAVING} query referencing either a group key expression or
 * an aggregate accumulator slot.
 */
public final class GroupedSelectItem {

    private final boolean aggregate;
    private final int index;
    private final String label;

    private GroupedSelectItem(boolean aggregate, int index, String label) {
        this.aggregate = aggregate;
        this.index = index;
        this.label = label;
    }

    /** Creates an output column backed by the group key at {@code keyIndex}. */
    public static GroupedSelectItem forKey(int keyIndex, String label) {
        return new GroupedSelectItem(false, keyIndex, label);
    }

    /** Creates an output column backed by the aggregate at {@code aggregateIndex}. */
    public static GroupedSelectItem forAggregate(int aggregateIndex, String label) {
        return new GroupedSelectItem(true, aggregateIndex, label);
    }

    /** Returns {@code true} if this column reads from an aggregate accumulator. */
    public boolean isAggregate() {
        return aggregate;
    }

    /** Returns the index into the group key list or aggregate item list. */
    public int getIndex() {
        return index;
    }

    /** Returns the output column label (alias if provided, otherwise expression text). */
    public String getLabel() {
        return label;
    }
}
