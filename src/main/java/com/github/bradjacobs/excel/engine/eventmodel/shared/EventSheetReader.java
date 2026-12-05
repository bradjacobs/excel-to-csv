/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.engine.eventmodel.shared;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.xml.sax.SAXException;

import java.io.IOException;
import java.io.InputStream;
import java.util.List;

public interface EventSheetReader {

    List<SheetSource> getSheetSources() throws IOException, InvalidFormatException;

    List<List<String>> read(InputStream inputStream) throws SAXException, IOException;
}
