package com.test.study.arithmetic;

import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.UncheckedIOException;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.time.Duration;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.TreeMap;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import java.util.zip.ZipFile;

/**
 * 解析新浪福彩3D开奖表格并导出为 Excel xlsx。
 */
public class Lotto3DExcelExporter {

    private static final String TARGET_URL = "https://lotto.sina.cn/trend/qxc_qlc_proxy.d.html?actionType=chzs&lottoType=3d";
    private static final Pattern TBODY_PATTERN = Pattern.compile("<tbody\\s+id=\\\"cpdata\\\">(.*?)</tbody>", Pattern.DOTALL);
    private static final Pattern TR_PATTERN = Pattern.compile("<tr[^>]*>(.*?)</tr>", Pattern.DOTALL);
    private static final Pattern TD_PATTERN = Pattern.compile("<td([^>]*)>(.*?)</td>", Pattern.DOTALL);
    private static final Pattern TAG_PATTERN = Pattern.compile("<[^>]+>");
    private static final Pattern ROW_XML_PATTERN = Pattern.compile("<row[^>]*>(.*?)</row>", Pattern.DOTALL);
    private static final Pattern CELL_XML_PATTERN = Pattern.compile("<c([^>]*)\\br=\\\"([A-L])\\d+\\\"([^>]*)>(.*?)</c>", Pattern.DOTALL);
    private static final Pattern TEXT_XML_PATTERN = Pattern.compile("<t[^>]*>(.*?)</t>", Pattern.DOTALL);
    private static final Pattern VALUE_XML_PATTERN = Pattern.compile("<v[^>]*>(.*?)</v>", Pattern.DOTALL);
    private static final Pattern SHARED_STRING_XML_PATTERN = Pattern.compile("<si[^>]*>(.*?)</si>", Pattern.DOTALL);

    private record Cell(String attrs, String text) {}

    private record Row(String issue, String awardNo, String sum, String hundred, String ten, String one,
                       String hundredPlusTen, String hundredMinusTen,
                       String hundredPlusOne, String hundredMinusOne,
                       String tenPlusOne, String tenMinusOne) {}

    public static void main(String[] args) throws Exception {
        Path output = args.length > 0 ? Path.of(args[0]) : Path.of("lotto_3d_result.xlsx");

        List<Row> existingRows = loadExistingRows(output);
        long maxExistingIssue = maxIssue(existingRows);
        String html = fetchHtml(TARGET_URL);
        List<Row> latestRows = parseRows(html, maxExistingIssue);
        List<Row> mergedRows = mergeRows(existingRows, latestRows);
        int appendCount = mergedRows.size() - existingRows.size();
        writeXlsx(output, mergedRows);

        System.out.println("导出完成: " + output.toAbsolutePath());
        System.out.println("当前最大期号: " + (maxExistingIssue > 0 ? maxExistingIssue : "无"));
        System.out.println("新增条数: " + Math.max(appendCount, 0));
        System.out.println("总记录数: " + mergedRows.size());
    }

    private static String fetchHtml(String url) throws IOException, InterruptedException {
        HttpClient client = HttpClient.newBuilder()
                .connectTimeout(Duration.ofSeconds(10))
                .build();

        HttpRequest request = HttpRequest.newBuilder(URI.create(url))
                .GET()
                .timeout(Duration.ofSeconds(20))
                .header("User-Agent", "Mozilla/5.0")
                .build();

        HttpResponse<String> response = client.send(request, HttpResponse.BodyHandlers.ofString(StandardCharsets.UTF_8));
        if (response.statusCode() != 200) {
            throw new IOException("请求失败, HTTP=" + response.statusCode());
        }
        return response.body();
    }

    private static List<Row> parseRows(String html, long minIssueExclusive) {
        Matcher tbodyMatcher = TBODY_PATTERN.matcher(html);
        if (!tbodyMatcher.find()) {
            throw new IllegalArgumentException("未找到开奖表格 tbody#cpdata");
        }

        String tbody = tbodyMatcher.group(1);
        Matcher trMatcher = TR_PATTERN.matcher(tbody);
        List<Row> rows = new ArrayList<>();

        while (trMatcher.find()) {
            String tr = trMatcher.group(1);
            List<Cell> cells = extractCells(tr);
            if (cells.size() < 7) {
                continue;
            }

            String issue = getCellText(cells, 0);
            String awardNo = getCellText(cells, 4).replaceAll("\\s+", "");
            String sum = getCellText(cells, 6);

            if (!isNewIssue(issue, minIssueExclusive) || !awardNo.matches("\\d{3}")) {
                continue;
            }

            String hundred = String.valueOf(awardNo.charAt(0));
            String ten = String.valueOf(awardNo.charAt(1));
            String one = String.valueOf(awardNo.charAt(2));
            int h = awardNo.charAt(0) - '0';
            int t = awardNo.charAt(1) - '0';
            int o = awardNo.charAt(2) - '0';
            rows.add(new Row(issue, awardNo, sum, hundred, ten, one,
                    String.valueOf(h + t), String.valueOf(Math.abs(h - t)),
                    String.valueOf(h + o), String.valueOf(Math.abs(h - o)),
                    String.valueOf(t + o), String.valueOf(Math.abs(t - o))));
        }

        return rows;
    }

    private static long maxIssue(List<Row> rows) {
        long maxIssue = 0;
        for (Row row : rows) {
            if (row.issue == null || row.issue.isBlank()) {
                continue;
            }
            try {
                maxIssue = Math.max(maxIssue, Long.parseLong(row.issue));
            } catch (NumberFormatException ignored) {
            }
        }
        return maxIssue;
    }

    private static boolean isNewIssue(String issue, long minIssueExclusive) {
        if (issue == null || issue.isBlank()) {
            return false;
        }
        try {
            return Long.parseLong(issue) > minIssueExclusive;
        } catch (NumberFormatException ignored) {
            return false;
        }
    }

    private static List<Cell> extractCells(String tr) {
        Matcher tdMatcher = TD_PATTERN.matcher(tr);
        List<Cell> cells = new ArrayList<>();
        while (tdMatcher.find()) {
            String attrs = tdMatcher.group(1) == null ? "" : tdMatcher.group(1);
            String inner = tdMatcher.group(2) == null ? "" : tdMatcher.group(2);
            String text = TAG_PATTERN.matcher(inner).replaceAll("").replace("&nbsp;", " ").trim();
            cells.add(new Cell(attrs, text));
        }
        return cells;
    }

    private static String getCellText(List<Cell> cells, int idx) {
        if (idx < 0 || idx >= cells.size()) {
            return "";
        }
        return cells.get(idx).text;
    }

    private static List<Row> loadExistingRows(Path file) throws IOException {
        if (!Files.exists(file) || Files.size(file) == 0) {
            return new ArrayList<>();
        }

        try (ZipFile zipFile = new ZipFile(file.toFile(), StandardCharsets.UTF_8)) {
            ZipEntry sheet = zipFile.getEntry("xl/worksheets/sheet1.xml");
            if (sheet == null) {
                return new ArrayList<>();
            }
            String sheetXml = new String(zipFile.getInputStream(sheet).readAllBytes(), StandardCharsets.UTF_8);
            return parseRowsFromSheetXml(sheetXml, loadSharedStrings(zipFile));
        }
    }

    private static List<String> loadSharedStrings(ZipFile zipFile) throws IOException {
        ZipEntry sharedStrings = zipFile.getEntry("xl/sharedStrings.xml");
        if (sharedStrings == null) {
            return List.of();
        }

        String xml = new String(zipFile.getInputStream(sharedStrings).readAllBytes(), StandardCharsets.UTF_8);
        List<String> values = new ArrayList<>();
        Matcher stringMatcher = SHARED_STRING_XML_PATTERN.matcher(xml);
        while (stringMatcher.find()) {
            String siXml = stringMatcher.group(1);
            StringBuilder value = new StringBuilder();
            Matcher textMatcher = TEXT_XML_PATTERN.matcher(siXml);
            while (textMatcher.find()) {
                value.append(unescapeXml(textMatcher.group(1)));
            }
            values.add(value.toString());
        }
        return values;
    }

    private static List<Row> parseRowsFromSheetXml(String sheetXml, List<String> sharedStrings) {
        List<Row> rows = new ArrayList<>();
        Matcher rowMatcher = ROW_XML_PATTERN.matcher(sheetXml);
        int rowIdx = 0;
        while (rowMatcher.find()) {
            rowIdx++;
            if (rowIdx == 1) {
                continue;
            }

            String rowXml = rowMatcher.group(1);
            Map<String, String> values = new TreeMap<>();
            Matcher cellMatcher = CELL_XML_PATTERN.matcher(rowXml);
            while (cellMatcher.find()) {
                String attrs = cellMatcher.group(1) + cellMatcher.group(3);
                String col = cellMatcher.group(2);
                String cellXml = cellMatcher.group(4);
                values.put(col, extractXmlCellText(attrs, cellXml, sharedStrings));
            }

            String issue = values.getOrDefault("A", "");
            if (issue.isBlank()) {
                continue;
            }
            rows.add(new Row(
                    issue,
                    values.getOrDefault("B", ""),
                    values.getOrDefault("C", ""),
                    values.getOrDefault("D", ""),
                    values.getOrDefault("E", ""),
                    values.getOrDefault("F", ""),
                    values.getOrDefault("G", ""),
                    values.getOrDefault("H", ""),
                    values.getOrDefault("I", ""),
                    values.getOrDefault("J", ""),
                    values.getOrDefault("K", ""),
                    values.getOrDefault("L", "")
            ));
        }
        return rows;
    }

    private static String extractXmlCellText(String attrs, String cellXml, List<String> sharedStrings) {
        Matcher textMatcher = TEXT_XML_PATTERN.matcher(cellXml);
        if (!textMatcher.find()) {
            Matcher valueMatcher = VALUE_XML_PATTERN.matcher(cellXml);
            if (!valueMatcher.find()) {
                return "";
            }

            String value = unescapeXml(valueMatcher.group(1));
            if (attrs.contains("t=\"s\"")) {
                try {
                    int index = Integer.parseInt(value);
                    return index >= 0 && index < sharedStrings.size() ? sharedStrings.get(index) : "";
                } catch (NumberFormatException ignored) {
                    return "";
                }
            }
            return value;
        }
        return unescapeXml(textMatcher.group(1));
    }

    private static List<Row> mergeRows(List<Row> existingRows, List<Row> latestRows) {
        List<Row> merged = new ArrayList<>(existingRows);
        Set<String> issueSet = new HashSet<>();
        for (Row row : existingRows) {
            if (row.issue != null && !row.issue.isBlank()) {
                issueSet.add(row.issue);
            }
        }
        for (Row row : latestRows) {
            if (row.issue == null || row.issue.isBlank()) {
                continue;
            }
            if (!issueSet.contains(row.issue)) {
                merged.add(row);
                issueSet.add(row.issue);
            }
        }
        return merged;
    }

    private static void writeXlsx(Path file, List<Row> rows) throws IOException {
        if (Files.exists(file) && Files.size(file) > 0) {
            replaceFirstSheet(file, sheetXml(rows));
            return;
        }

        writeNewXlsx(file, rows);
    }

    private static void writeNewXlsx(Path file, List<Row> rows) throws IOException {
        try (OutputStream os = Files.newOutputStream(file);
             ZipOutputStream zos = new ZipOutputStream(os, StandardCharsets.UTF_8)) {
            writeZipEntry(zos, "[Content_Types].xml", contentTypesXml());
            writeZipEntry(zos, "_rels/.rels", relsXml());
            writeZipEntry(zos, "xl/workbook.xml", workbookXml());
            writeZipEntry(zos, "xl/_rels/workbook.xml.rels", workbookRelsXml());
            writeZipEntry(zos, "xl/worksheets/sheet1.xml", sheetXml(rows));
        }
    }

    private static void replaceFirstSheet(Path file, String sheetXml) throws IOException {
        Path absoluteFile = file.toAbsolutePath();
        Path tempFile = Files.createTempFile(absoluteFile.getParent(), absoluteFile.getFileName().toString(), ".tmp");

        try (ZipFile zipFile = new ZipFile(file.toFile(), StandardCharsets.UTF_8);
             OutputStream os = Files.newOutputStream(tempFile);
             ZipOutputStream zos = new ZipOutputStream(os, StandardCharsets.UTF_8)) {
            zipFile.stream().forEach(entry -> {
                if ("xl/worksheets/sheet1.xml".equals(entry.getName())) {
                    return;
                }
                try {
                    zos.putNextEntry(new ZipEntry(entry.getName()));
                    if (!entry.isDirectory()) {
                        try (InputStream is = zipFile.getInputStream(entry)) {
                            is.transferTo(zos);
                        }
                    }
                    zos.closeEntry();
                } catch (IOException e) {
                    throw new UncheckedIOException(e);
                }
            });
            writeZipEntry(zos, "xl/worksheets/sheet1.xml", sheetXml);
        } catch (UncheckedIOException e) {
            throw e.getCause();
        }

        Files.move(tempFile, file, StandardCopyOption.REPLACE_EXISTING);
    }

    private static void writeZipEntry(ZipOutputStream zos, String name, String content) throws IOException {
        zos.putNextEntry(new ZipEntry(name));
        zos.write(content.getBytes(StandardCharsets.UTF_8));
        zos.closeEntry();
    }

    private static String contentTypesXml() {
        return """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """;
    }

    private static String relsXml() {
        return """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """;
    }

    private static String workbookXml() {
        return """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="开奖结果" sheetId="1" r:id="rId1"/>
                  </sheets>
                </workbook>
                """;
    }

    private static String workbookRelsXml() {
        return """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """;
    }

    private static String sheetXml(List<Row> rows) {
        StringBuilder sb = new StringBuilder();
        sb.append("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>
                """);

        int rowNum = 1;
        sb.append("<row r=\"").append(rowNum).append("\">");
        appendInlineStrCell(sb, "A", rowNum, "期号");
        appendInlineStrCell(sb, "B", rowNum, "奖号");
        appendInlineStrCell(sb, "C", rowNum, "和值");
        appendInlineStrCell(sb, "D", rowNum, "百位号码");
        appendInlineStrCell(sb, "E", rowNum, "十位号码");
        appendInlineStrCell(sb, "F", rowNum, "个位号码");
        appendInlineStrCell(sb, "G", rowNum, "百位加十位");
        appendInlineStrCell(sb, "H", rowNum, "百位减十位");
        appendInlineStrCell(sb, "I", rowNum, "百位加个位");
        appendInlineStrCell(sb, "J", rowNum, "百位减个位");
        appendInlineStrCell(sb, "K", rowNum, "十位加个位");
        appendInlineStrCell(sb, "L", rowNum, "十位减个位");
        sb.append("</row>");

        for (Row row : rows) {
            rowNum++;
            sb.append("<row r=\"").append(rowNum).append("\">");
            appendInlineStrCell(sb, "A", rowNum, row.issue);
            appendInlineStrCell(sb, "B", rowNum, row.awardNo);
            appendInlineStrCell(sb, "C", rowNum, row.sum);
            appendInlineStrCell(sb, "D", rowNum, row.hundred);
            appendInlineStrCell(sb, "E", rowNum, row.ten);
            appendInlineStrCell(sb, "F", rowNum, row.one);
            appendInlineStrCell(sb, "G", rowNum, row.hundredPlusTen);
            appendInlineStrCell(sb, "H", rowNum, row.hundredMinusTen);
            appendInlineStrCell(sb, "I", rowNum, row.hundredPlusOne);
            appendInlineStrCell(sb, "J", rowNum, row.hundredMinusOne);
            appendInlineStrCell(sb, "K", rowNum, row.tenPlusOne);
            appendInlineStrCell(sb, "L", rowNum, row.tenMinusOne);
            sb.append("</row>");
        }

        sb.append("""
                  </sheetData>
                </worksheet>
                """);
        return sb.toString();
    }

    private static void appendInlineStrCell(StringBuilder sb, String col, int row, String value) {
        sb.append("<c r=\"").append(col).append(row).append("\" t=\"inlineStr\"><is><t>")
                .append(escapeXml(value))
                .append("</t></is></c>");
    }

    private static String escapeXml(String value) {
        if (value == null) {
            return "";
        }
        return value.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
                .replace("\"", "&quot;")
                .replace("'", "&apos;");
    }

    private static String unescapeXml(String value) {
        if (value == null) {
            return "";
        }
        return value.replace("&lt;", "<")
                .replace("&gt;", ">")
                .replace("&quot;", "\"")
                .replace("&apos;", "'")
                .replace("&amp;", "&");
    }
}
