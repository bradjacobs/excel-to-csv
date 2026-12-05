package com.github.bradjacobs.excel.engine.eventmodel.shared;

public interface SheetContentEmitPolicy {
    boolean shouldEmitRow(int rowIndex);

    boolean shouldEmitColumn(int columnIndex);

    default boolean shouldEmitCell(int rowIndex, int columnIndex) {
        return shouldEmitRow(rowIndex) && shouldEmitColumn(columnIndex);
    }
}
