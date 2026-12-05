/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.engine.eventmodel.xssfb;

import com.github.bradjacobs.excel.config.SheetConfig;
import com.github.bradjacobs.excel.engine.eventmodel.shared.SheetSource;
import com.github.bradjacobs.excel.engine.eventmodel.shared.EventSheetProvider;
import com.github.bradjacobs.excel.engine.eventmodel.shared.EventSheetReader;
import com.github.bradjacobs.excel.engine.eventmodel.shared.SheetContentHandler;
import com.github.bradjacobs.excel.engine.eventmodel.shared.SheetVisibilityTracker;
import com.github.bradjacobs.excel.engine.rows.StringRowConsumer;
import com.github.bradjacobs.excel.engine.shared.ExcelDataFormatters;
import com.github.bradjacobs.excel.sanitize.CellValueSanitizer;
import org.apache.poi.ooxml.POIXMLException;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.xssf.binary.XSSFBCommentsTable;
import org.apache.poi.xssf.binary.XSSFBSharedStringsTable;
import org.apache.poi.xssf.binary.XSSFBSheetHandler;
import org.apache.poi.xssf.binary.XSSFBStylesTable;
import org.apache.poi.xssf.eventusermodel.XSSFBReader;
import org.apache.poi.xssf.eventusermodel.XSSFSheetXMLHandler;
import org.apache.poi.xssf.model.SharedStrings;
import org.xml.sax.SAXException;

import java.io.IOException;
import java.io.InputStream;
import java.util.List;

/*
TODO: NOTE this class references POI classes that are marked as "internal"
 */
public class XssfbEventSheetReader implements EventSheetReader {

    private static final XssfbDateWindowingDetector DATE_WINDOWING_DETECTOR =
            new XssfbDateWindowingDetector();
    private static final XSSFBCommentsTable EMPTY_COMMENTS = null;
    private static final boolean FORMULAS_NOT_RESULTS = false;
    private static final EventSheetProvider EVENT_SHEET_PROVIDER =
            new EventSheetProvider();
    private static final String INITIALIZATION_FAILURE_MESSAGE = "Failed to initialize XssfbEventSheetReader";

    private final XSSFBReader reader;
    private final SheetConfig sheetConfig;
    private final SharedStrings sharedStrings;
    private final XSSFBStylesTable styles;
    private final DataFormatter dataFormatter;

    public static XssfbEventSheetReader create(
            OPCPackage pkg,
            SheetConfig config) {
        try {
            XSSFBReader reader = new XSSFBReader(pkg);

            return new XssfbEventSheetReader(
                    reader,
                    config,
                    new XSSFBSharedStringsTable(pkg),
                    reader.getXSSFBStylesTable(),
                    createDataFormatter(reader));
        }
        catch (IOException | POIXMLException | SAXException | OpenXML4JException e) {
            throw new IllegalStateException(
                    INITIALIZATION_FAILURE_MESSAGE + e.getMessage(), e);
        }
    }

    private XssfbEventSheetReader(
            XSSFBReader reader,
            SheetConfig config,
            SharedStrings sharedStrings,
            XSSFBStylesTable styles,
            DataFormatter dataFormatter) {
        this.reader = reader;
        this.sheetConfig = config;
        this.sharedStrings = sharedStrings;
        this.styles = styles;
        this.dataFormatter = dataFormatter;
    }

    @Override
    public List<SheetSource> getSheetSources() throws IOException, InvalidFormatException {
        return EVENT_SHEET_PROVIDER.getSheets(reader);
    }

    @Override
    public List<List<String>> read(InputStream inputStream)
            throws SAXException, IOException {
        StringRowConsumer stringRowConsumer = createStringRowConsumer();
        XSSFBSheetHandler sheetHandler = createSheetHandler(inputStream, stringRowConsumer);
        sheetHandler.parse();
        return stringRowConsumer.generateRowDataList();
    }

    private StringRowConsumer createStringRowConsumer() {
        return StringRowConsumer.of(
                sheetConfig.skipBlankRows(),
                sheetConfig.skipBlankColumns()
        );
    }

    private XSSFBSheetHandler createSheetHandler(
            InputStream inputStream,
            StringRowConsumer rowConsumer) {
        return sheetConfig.skipHiddenCells()
                ? createVisibleAwareHandler(inputStream, rowConsumer)
                : createDefaultHandler(inputStream, rowConsumer);
    }

    private XSSFBSheetHandler createDefaultHandler(
            InputStream inputStream,
            StringRowConsumer rowConsumer) {

        SheetContentHandler handler = new SheetContentHandler(
                rowConsumer,
                createCellValueSanitizer(sheetConfig)
        );
        XssfbCustomSheetContentsHandlerWrapper handlerWrapper = createHandlerWrapper(handler);

        return new XSSFBSheetHandler(
                inputStream,
                styles,
                EMPTY_COMMENTS,
                sharedStrings,
                handlerWrapper,
                FORMULAS_NOT_RESULTS
        );
    }

    private XSSFBSheetHandler createVisibleAwareHandler(
            InputStream inputStream,
            StringRowConsumer rowConsumer) {
        SheetVisibilityTracker sheetVisibilityTracker = new SheetVisibilityTracker();

        SheetContentHandler handler = new SheetContentHandler(
                rowConsumer,
                createCellValueSanitizer(sheetConfig),
                sheetVisibilityTracker
        );
        XssfbCustomSheetContentsHandlerWrapper handlerWrapper = createHandlerWrapper(handler);

        return new XssfbVisibleAwareSheetHandler(
                inputStream,
                styles,
                EMPTY_COMMENTS,
                sharedStrings,
                handlerWrapper,
                FORMULAS_NOT_RESULTS,
                sheetVisibilityTracker
        );
    }

    private XssfbCustomSheetContentsHandlerWrapper createHandlerWrapper(
            XSSFSheetXMLHandler.SheetContentsHandler handler) {
        return new XssfbCustomSheetContentsHandlerWrapper(handler, dataFormatter);
    }

    private static DataFormatter createDataFormatter(XSSFBReader reader)
            throws IOException, OpenXML4JException {
        boolean requires1904DateWindowing =
                DATE_WINDOWING_DETECTOR.is1904DateWindowing(reader);
        return ExcelDataFormatters.withDateWindowing(requires1904DateWindowing);
    }

    private static CellValueSanitizer createCellValueSanitizer(SheetConfig sheetConfig) {
        return new CellValueSanitizer(sheetConfig.trimStringValues(), sheetConfig.sanitizeTypes());
    }
}
