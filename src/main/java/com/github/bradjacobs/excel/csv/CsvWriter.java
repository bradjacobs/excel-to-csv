/*
 * This file is subject to the terms and conditions defined in the 'LICENSE' file.
 */
package com.github.bradjacobs.excel.csv;

import com.github.bradjacobs.excel.model.SheetContent;
import org.apache.commons.collections4.CollectionUtils;
import org.apache.commons.io.FilenameUtils;
import org.apache.commons.lang3.Validate;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Set;
import java.util.function.Predicate;

/**
 * Simple version of a CSV Writer
 * For more advanced CSV writing features, it's
 * better to use one of the existing public libraries, such as
 * - OpenCSV
 * - Apache Commons CSV
 * - FastCSV
 */
public class CsvWriter {
    private static final Set<String> ALLOWED_OUTPUT_FILE_EXTENSIONS = Set.of("csv", "txt", "");
    private static final Set<Character> VALID_DELIMITERS = Set.of(',', '\t', ';', ':', '|');
    private static final String BOM = "\uFEFF"; // byte order marker for files with unicode.

    private static final QuoteMode DEFAULT_MODE = QuoteMode.NORMAL;
    private static final RecordSeparator DEFAULT_SEPARATOR = RecordSeparator.SYSTEM;
    private static final char DEFAULT_DELIMITER = ',';
    private static final boolean DEFAULT_SAVE_W_BOM = true;
    private static final boolean DEFAULT_ALLOW_OVERWRITE_FILE = false;

    private final Predicate<String> quoteRule;
    private final RecordSeparator recordSeparator;
    private final char delimiter;
    private final boolean saveUnicodeFileWithBom;
    private final boolean allowOverwriteFile;

    public enum RecordSeparator {
        SYSTEM(System.lineSeparator()),
        CRLF ("\r\n"),
        LF ("\n");

        private final String separator;

        RecordSeparator(String s) {
            separator = s;
        }

        @Override
        public String toString() {
            return separator;
        }
    }

    public static void writeToFile(Path outputPath, SheetContent sheetContent) throws IOException {
        writeToFile(outputPath, sheetContent, DEFAULT_MODE);
    }

    public static void writeToFile(Path outputPath, SheetContent sheetContent, QuoteMode quoteMode) throws IOException {
        CsvWriter csvWriter = CsvWriter.builder().quoteMode(quoteMode).build();
        csvWriter.saveToFile(outputPath, sheetContent);
    }

    public static void writeToDirectory(Path outputDirectory, List<SheetContent> sheetContents) throws IOException {
        writeToDirectory(outputDirectory, sheetContents, DEFAULT_MODE);
    }

    public static void writeToDirectory(Path outputDirectory, List<SheetContent> sheetContents, QuoteMode quoteMode) throws IOException {
        CsvWriter csvWriter = CsvWriter.builder().quoteMode(quoteMode).build();
        csvWriter.saveToDirectory(outputDirectory, sheetContents);
    }

    private CsvWriter(Builder builder) {
        this.quoteRule = builder.quoteMode.createPredicate(builder.delimiter);
        this.recordSeparator = builder.recordSeparator;
        this.delimiter = builder.delimiter;
        this.allowOverwriteFile = builder.allowOverwriteFile;
        this.saveUnicodeFileWithBom = builder.saveUnicodeFileWithBom;
    }

    /**
     * Write the CSV data string out to a file.
     * @param sheetContent the data to write out.
     * @param outputPath destination file.
     */
    public void saveToFile(Path outputPath, SheetContent sheetContent) throws IOException {
        validateOutputFileParameter(outputPath);
        String csvContent = toCsv(sheetContent);
        saveToFile(outputPath, csvContent);
    }

    public void saveToFile(File outputFile, SheetContent sheetContent) throws IOException {
        saveToFile(fileToPath(outputFile), sheetContent);
    }

    public void saveToDirectory(Path outputDirectory, List<SheetContent> sheetContentList) throws IOException {
        validateOutputDirectoryParameter(outputDirectory);
        // TODO - make error messages less klunky.
        Validate.isTrue(!CollectionUtils.isEmpty(sheetContentList), "Must supply at least one sheetContent to write.");
        Validate.isTrue(!containsMissingSheetName(sheetContentList), "Must supply a non-empty sheetName for each sheetContent to write.");
        Validate.isTrue(!containsDuplicateSheetName(sheetContentList), "Must supply unique sheetNames for each sheetContent to write.");

        Map<Path, SheetContent> fileToSheetContentMap = new LinkedHashMap<>();
        // first create all the output file paths and validate.
        for (SheetContent sheetContent : sheetContentList) {
            Path outputPath = buildOutputFilePath(outputDirectory, sheetContent);
            fileToSheetContentMap.put(outputPath, sheetContent);
        }

        // do the file writes.
        for (Map.Entry<Path, SheetContent> entry : fileToSheetContentMap.entrySet()) {
            Path outputPath = entry.getKey();
            SheetContent sheetContent = entry.getValue();
            String csvContent = toCsv(sheetContent);
            saveToFile(outputPath, csvContent);
        }
    }

    private static Path fileToPath(File file) {
        return file != null ? file.toPath() : null;
    }

    /**
     * Convert the sheetContent into a single CSV string.
     *   (quotes will be applied on values as needed)
     * @param sheetContent sheetContent
     * @return csv file string
     */
    public String toCsv(SheetContent sheetContent) {
        if (sheetContent == null || sheetContent.isEmpty()) {
            return "";
        }
        List<List<String>> rows = sheetContent.getRows();
        String newLineSeparator = this.recordSeparator.toString();

        StringBuilder sb = new StringBuilder();
        int columnCount = sheetContent.getColumnCount();
        int lastColumnIndex = columnCount - 1;

        for (List<String> row : rows) {
            if (!sb.isEmpty()) {
                sb.append(newLineSeparator);
            }
            for (int i = 0; i < columnCount; i++) {
                String cellValue = row.get(i);
                if (quoteRule.test(cellValue)) {
                    // must first escape double quotes
                    cellValue = escapeDoubleQuotes(cellValue);
                    sb.append('\"').append(cellValue).append('\"');
                }
                else {
                    sb.append(cellValue);
                }

                if (i != lastColumnIndex) {
                    sb.append(this.delimiter);
                }
            }
        }
        return sb.toString();
    }

    private static String escapeDoubleQuotes(String value) {
        if (value.contains("\"")) {
            return value.replace("\"", "\"\"");
        }
        return value;
    }

    private void saveToFile(Path outputPath, String csvContent) throws IOException {
        Files.writeString(outputPath,
                prepareCsvContentForWriting(csvContent),
                StandardCharsets.UTF_8);
    }

    private String prepareCsvContentForWriting(String csvContent) {
        // prepend the 'bom' so that Unicode characters will render correctly
        if (saveUnicodeFileWithBom && containsUnicode(csvContent)) {
            return BOM + csvContent;
        }
        return csvContent;
    }

    private Path buildOutputFilePath(Path outputDirectory, SheetContent sheetContent) {
        Path normalizedOutputDirectory = outputDirectory.toAbsolutePath().normalize();
        String fileName = sheetContent.getSheetName().trim() + ".csv";
        Path outputPath = normalizedOutputDirectory.resolve(fileName).normalize();

        Validate.isTrue(outputPath.startsWith(normalizedOutputDirectory),
                "Sheet name produces an output path outside the target directory: %s",
                sheetContent.getSheetName());
        validateOutputFileParameter(outputPath);
        return outputPath;
    }

    private static boolean containsUnicode(String input) {
        return input.chars().anyMatch(ch -> ch > 127);
    }

    /**
     * Some sanity checks on the outputFile parameter
     * @param outputFile the destination CSV output file.
     * @throws IllegalArgumentException if a problem was detected with the File object.
     */
    private void validateOutputFileParameter(Path outputFile) throws IllegalArgumentException {
        Validate.isTrue(outputFile != null, "Must supply outputFile location to save CSV data.");
        Path absOutputFile = outputFile.toAbsolutePath().normalize();
        Validate.isTrue(!Files.isDirectory(absOutputFile), "The outputFile cannot be an existing directory.");

        Path fileNamePath = absOutputFile.getFileName();
        String fileName = fileNamePath != null ? fileNamePath.toString() : "";
        // confirm the output file has an allowed file extension
        String ext = FilenameUtils.getExtension(fileName);
        Validate.isTrue(ALLOWED_OUTPUT_FILE_EXTENSIONS.contains(ext.toLowerCase(Locale.ROOT)),
                "Illegal outputFile extension '%s'.  Must be either 'csv', 'txt' or blank", ext);

        Path parentDirectory = absOutputFile.getParent();
        if (parentDirectory == null) {
            throw new IllegalArgumentException(
                    "Attempted to save CSV output file in a non-existent directory: " + absOutputFile
            );
        }

        Validate.isTrue(Files.isDirectory(parentDirectory),
                "Attempted to save CSV output file in a non-existent directory: " + absOutputFile);
        Validate.isTrue( Files.isWritable(parentDirectory),
                "Attempted to save CSV output file in a non-writable directory: " + absOutputFile);
        Validate.isTrue(allowOverwriteFile || !Files.exists(absOutputFile),
                "Attempted to overwrite an existing file: " + fileName);
    }

    private void validateOutputDirectoryParameter(Path outputDirectory) throws IllegalArgumentException {
        Validate.isTrue(outputDirectory != null, "Must supply outputDirectory location to save CSV files.");
        Validate.isTrue(Files.isDirectory(outputDirectory), "Must supply a valid directory to write CSV data.");
        Validate.isTrue(Files.isWritable(outputDirectory), "The output directory is not writable: " + outputDirectory);
    }

    private static boolean containsMissingSheetName(List<SheetContent> sheetContentList) {
        return sheetContentList.stream()
                .anyMatch(obj -> obj == null ||
                        obj.getSheetName() == null ||
                        obj.getSheetName().trim().isEmpty());
    }

    private static boolean containsDuplicateSheetName(List<SheetContent> sheetContentList) {
        Set<String> sheetNames = new HashSet<>();
        for (SheetContent sheetContent : sheetContentList) {
            String sheetName = sheetContent.getSheetName().trim();
            if (!sheetNames.add(sheetName)) {
                return true;
            }
        }
        return false;
    }

    public static Builder builder() {
        return new Builder();
    }

    public static class Builder {
        private QuoteMode quoteMode = DEFAULT_MODE;
        private RecordSeparator recordSeparator = DEFAULT_SEPARATOR;
        private char delimiter = DEFAULT_DELIMITER;
        private boolean saveUnicodeFileWithBom = DEFAULT_SAVE_W_BOM;
        private boolean allowOverwriteFile = DEFAULT_ALLOW_OVERWRITE_FILE;

        private Builder() {}

        public Builder quoteMode(QuoteMode quoteMode) {
            Validate.isTrue(quoteMode != null, "QuoteMode cannot be null.");
            this.quoteMode = quoteMode;
            return this;
        }

        public Builder separator(RecordSeparator recordSeparator) {
            Validate.isTrue(recordSeparator != null, "RecordSeparator cannot be null.");
            this.recordSeparator = recordSeparator;
            return this;
        }

        public Builder delimiter(char delimiter) {
            Validate.isTrue(VALID_DELIMITERS.contains(delimiter), "Invalid delimiter: " + delimiter);
            this.delimiter = delimiter;
            return this;
        }

        /**
         * Use a BOM when writing an output file if data contains 'Unicode characters'
         * @param saveUnicodeFileWithBom (defaults to true)
         */
        public Builder saveUnicodeFileWithBom(boolean saveUnicodeFileWithBom) {
            this.saveUnicodeFileWithBom = saveUnicodeFileWithBom;
            return this;
        }

        public Builder allowOverwriteFile(boolean allowOverwriteFile) {
            this.allowOverwriteFile = allowOverwriteFile;
            return this;
        }

        public CsvWriter build() {
            return new CsvWriter(this);
        }
    }
}
