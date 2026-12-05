/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.engine.rows;

import org.apache.commons.lang3.StringUtils;

import java.util.ArrayList;
import java.util.List;
import java.util.function.Consumer;

import static com.github.bradjacobs.excel.util.RowDataUtil.toArray;
import static com.github.bradjacobs.excel.util.RowDataUtil.toUnmodifiableRows;

/**
 * StringRowConsumer handles processing of String rows from Excel files.
 * Specifically:
 * - logic with normalizing all rows to be the same length
 * - pruning blank rows (if configured)
 * - pruning blank columns (if configured)
 * - any special case logic regarding nulls
 * - Ensure the last row and last column have some data (i.e., not empty)
 * <p>
 * This consumer does _not_ include:
 * - any logic regarding if rows/columns are 'visible' in Excel
 * - trimming or sanitizing cell values
 */
public class StringRowConsumer implements Consumer<List<String>> {

    public enum BlankRemoval {
        NONE(false, false),
        ROWS(true, false),
        COLUMNS(false, true),
        ROWS_AND_COLUMNS(true, true);

        private final boolean skipBlankRows;
        private final boolean skipBlankColumns;

        BlankRemoval(boolean skipBlankRows, boolean skipBlankColumns) {
            this.skipBlankRows = skipBlankRows;
            this.skipBlankColumns = skipBlankColumns;
        }
    }

    private static final String BLANK = "";

    private final boolean skipBlankRows;
    private final boolean skipBlankColumns;

    /**
     * Holds current row data consumed.
     */
    private final List<List<String>> rows = new ArrayList<>();
    private boolean finalized = false; // internal flag to support Idempotency
    /**
     * The current maximum column count observed after normalizing rows.
     */
    private int maxColumnCount = 0;

    /**
     * Tracks which columns contain at least one non-blank value.
     * Only used when {@link #skipBlankColumns} is enabled.
     */
    // note: could use a bitset instead of a list, but this seems simpler.
    private final List<Boolean> keepColumnsFlags = new ArrayList<>();
    private int keepColumnsCount = 0;

    public static StringRowConsumer of(BlankRemoval removal) {
        if (removal == null) {
            removal = BlankRemoval.NONE;
        }
        return of(removal.skipBlankRows, removal.skipBlankColumns);
    }

    public static StringRowConsumer of(
            boolean skipBlankRows,
            boolean skipBlankColumns) {
        return new StringRowConsumer(skipBlankRows, skipBlankColumns);
    }

    private StringRowConsumer(boolean skipBlankRows, boolean skipBlankColumns) {
        this.skipBlankRows = skipBlankRows;
        this.skipBlankColumns = skipBlankColumns;
    }

    public int getRowCount() {
        return rows.size();
    }

    /**
     * Consumes all the String value rows read from the Excel file.
     */
    @Override
    public void accept(List<String> row) {
        if (finalized) {
            throw new IllegalStateException("Cannot accept rows after finalization");
        }
        if (skipBlankRows && isEmptyRow(row)) {
            return;
        }
        rows.add(normalizeRow(row));
    }

    public List<List<String>> generateRowDataList() {
        performFinalRowCleanUpIfNeeded();
        return toUnmodifiableRows(rows);
    }

    public String[][] generateMatrix() {
        performFinalRowCleanUpIfNeeded();
        return toArray(rows);
    }

    private List<String> normalizeRow(List<String> input) {
        // wrap the input list with our own ArrayList, since
        // the input list might be a read-only list.
        List<String> row = (input == null) ? new ArrayList<>() : new ArrayList<>(input);

        // replace any 'nulls' with empty string for consistency.
        row.replaceAll(s -> s == null ? BLANK : s);

        // If we previously saw a wider row, pad this one.
        padRowRightToWidth(row, maxColumnCount);

        // If this row is wider than the current max, trim trailing blanks (if any),
        // then update the max column count and (optionally) the column bookkeeping structures.
        if (row.size() > maxColumnCount) {
            trimRowTrailingBlanksPastMaxWidth(row, maxColumnCount);
            maxColumnCount = row.size();
            ensureColumnTrackingCapacity(maxColumnCount);
        }

        updateKeepColumnFlags(row);
        return row;
    }

    private static void padRowRightToWidth(List<String> row, int targetWidth) {
        while (row.size() < targetWidth) {
            row.add(BLANK);
        }
    }

    /**
     * Removes trailing blank cells beyond the previous max width.
     * Keeps data if a non-blank value is encountered.
     */
    private static void trimRowTrailingBlanksPastMaxWidth(List<String> row, int previousMaxWidth) {
        for (int i = row.size() - 1; i >= previousMaxWidth; i--) {
            String value = row.get(i);
            if (StringUtils.isNotEmpty(value))  {
                break;
            }
            row.remove(i);
        }
    }

    private void ensureColumnTrackingCapacity(int width) {
        if (!skipBlankColumns) {
            return;
        }
        while (keepColumnsFlags.size() < width) {
            keepColumnsFlags.add(Boolean.FALSE);
        }
    }

    private void updateKeepColumnFlags(List<String> row) {
        // bail early if not configured to skip blank columns.
        if (!skipBlankColumns) {
            return;
        }
        // if all tracked columns have already been detected
        // to have a value, then return.
        if (keepColumnsCount >= keepColumnsFlags.size()) {
            return;
        }

        int limit = Math.min(row.size(), keepColumnsFlags.size());
        for (int i = 0; i < limit; i++) {
            // if the column flags indicate there is no value
            // for the current column and the given row does have
            // a value for the column, then set the keepColumnFlag to true.
            if (!keepColumnsFlags.get(i) && !row.get(i).isEmpty()) {
                keepColumnsFlags.set(i, Boolean.TRUE);
                keepColumnsCount++;
                if (keepColumnsCount >= keepColumnsFlags.size()) {
                    return;
                }
            }
        }
    }

    private void performFinalRowCleanUpIfNeeded() {
        if (finalized) {
            return;
        }
        removeTrailingBlankRows();
        // Ensure all rows have are uniform width before potentially filtering columns.
        for (List<String> row : rows) {
            padRowRightToWidth(row, maxColumnCount);
        }
        filterBlankColumnsIfNeeded();
        finalized = true;
    }

    /**
     * Trim off any trailing blank rows (so the last row always has data)
     */
    private void removeTrailingBlankRows() {
        while (!rows.isEmpty() && isEmptyRow(rows.get(rows.size() - 1))) {
            rows.remove(rows.size() - 1);
        }
    }

    private void filterBlankColumnsIfNeeded() {
        if (!shouldFilterBlankColumns()) {
            return;
        }

        // iterate over all the flags and remove
        // any columns that are not marked as 'keep'
        for (int i = keepColumnsFlags.size() - 1; i >= 0; i--) {
            if (! keepColumnsFlags.get(i)) {
                for (List<String> row : rows) {
                    row.remove(i);
                }
            }
        }
    }

    /**
     * Simple check to see if any blank column removal is needed.
     * @return true if there are one or more blank columns to remove.
     */
    private boolean shouldFilterBlankColumns() {
        return skipBlankColumns
                && !rows.isEmpty()
                && keepColumnsCount < keepColumnsFlags.size();
    }

    /**
     * Check if a row is considered to be 'blank/empty'
     */
    private static boolean isEmptyRow(List<String> rowData) {
        return rowData == null || rowData.stream().allMatch(StringUtils::isEmpty);
    }
}
