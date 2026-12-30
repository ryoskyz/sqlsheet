/*
 * Copyright 2026 sqlsheet contributors
 *
 * Licensed under the Apache License, Version 2.0 (the "License"); you may not use this file except
 * in compliance with the License. You may obtain a copy of the License at
 *
 * http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software distributed under the License
 * is distributed on an "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express
 * or implied. See the License for the specific language governing permissions and limitations under
 * the License.
 */
package com.sqlsheet.util;

/**
 * Utility helpers for validating resource and archive entry paths against traversal segments.
 */
public final class SafePath {

    private SafePath() {
        // utility class
    }

    /**
     * Returns {@code true} if the slash-normalized path contains a {@code ..} traversal segment.
     *
     * @param normalizedPath path using {@code /} as separator
     * @return {@code true} when a {@code ..} segment is present
     */
    public static boolean containsParentSegment(String normalizedPath) {
        int start = 0;
        while (start < normalizedPath.length()) {
            int slash = normalizedPath.indexOf('/', start);
            int end = slash < 0 ? normalizedPath.length() : slash;
            if ("..".equals(normalizedPath.substring(start, end))) {
                return true;
            }
            if (slash < 0) {
                break;
            }
            start = slash + 1;
        }
        return false;
    }
}
