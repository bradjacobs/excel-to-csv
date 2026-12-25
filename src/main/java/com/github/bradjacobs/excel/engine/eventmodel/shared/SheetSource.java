/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.engine.eventmodel.shared;

import com.github.bradjacobs.excel.request.SheetInfo;

import java.io.InputStream;

public record SheetSource(
        int index,
        String name,
        InputStream inputStream)
    implements SheetInfo {
}
