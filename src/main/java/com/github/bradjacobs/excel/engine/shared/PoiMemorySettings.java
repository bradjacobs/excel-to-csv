/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.engine.shared;

public final class PoiMemorySettings {
    private static final int MAX_BYTE_ARRAY_SIZE = Integer.MAX_VALUE;

    private PoiMemorySettings() {}

    public static void allowLargeWorkbooks() {
        // override the internal POI utils size limit to allow for 'bigger Excel files'
        //   (as of POI version 5.2.0 the default value is 100_000_000)
        org.apache.poi.util.IOUtils.setByteArrayMaxOverride(MAX_BYTE_ARRAY_SIZE);
    }
}
