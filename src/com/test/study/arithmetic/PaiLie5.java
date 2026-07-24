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
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.TreeMap;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

public class PaiLie5 {

    private static final String TARGET_URL = "https://m.china-lottery.cn/zschart?frm=z_baidu&lotteryId=1004";

    private static final Pattern NUXT_PARAMS_PATTERN = Pattern.compile("window\\.__NUXT__=\\(function\\(([^)]*?)\\)\\{", Pattern.DOTALL);
    private static final Pattern ISSUE_AWARR_PATTERN = Pattern.compile("issueName:\\\"(\\d+)\\\",awArr:\\[(.*?)]", Pattern.DOTALL);
    private static final Pattern ROW_XML_PATTERN = Pattern.compile("<row[^>]*>(.*?)</row>", Pattern.DOTALL);
    private static final Pattern CELL_XML_PATTERN = Pattern.compile("<c([^>]*)\\br=\\\"([A-Z])\\d+\\\"([^>]*)>(.*?)</c>", Pattern.DOTALL);
    private static final Pattern TEXT_XML_PATTERN = Pattern.compile("<t[^>]*>(.*?)</t>", Pattern.DOTALL);
    private static final Pattern VALUE_XML_PATTERN = Pattern.compile("<v[^>]*>(.*?)</v>", Pattern.DOTALL);
    private static final Pattern SHARED_STRING_XML_PATTERN = Pattern.compile("<si[^>]*>(.*?)</si>", Pattern.DOTALL);

    private static final String[] POSITION_HEADERS = {"万位", "千位", "百位", "十位", "个位"};
    private static final String[] HEADER_TITLES;
    private static final int[][] PAIRS;

    static {
        List<String> headers = new ArrayList<>();
        headers.add("期号");
        for (String h : POSITION_HEADERS) {
            headers.add(h);
        }

        List<int[]> pairs = new ArrayList<>();
        for (int i = 0; i < POSITION_HEADERS.length; i++) {
            for (int j = i + 1; j < POSITION_HEADERS.length; j++) {
                pairs.add(new int[]{i, j});
                headers.add(POSITION_HEADERS[i] + "加" + POSITION_HEADERS[j]);
                headers.add(POSITION_HEADERS[i] + "减" + POSITION_HEADERS[j]);
            }
        }

        HEADER_TITLES = headers.toArray(new String[0]);
        PAIRS = pairs.toArray(new int[0][]);
    }

    private record Row(String issue, String[] digits) {}

    public static void main(String[] args) throws Exception {
        Path output = args.length > 0 ? Path.of(args[0]) : Path.of("pailie5_result.xlsx");

        List<Row> existingRows = loadExistingRows(output);
        long maxExistingIssue = maxIssue(existingRows);
        String html = fetchHtml(TARGET_URL);
        List<Row> latestRows = parseRowsFromNuxt(html, maxExistingIssue);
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

    private static List<Row> parseRowsFromNuxt(String html, long minIssueExclusive) {
        int start = html.indexOf("window.__NUXT__=(function(");
        if (start < 0) {
            throw new IllegalArgumentException("未找到 window.__NUXT__ 数据");
        }

        int scriptEnd = html.indexOf("</script>", start);
        if (scriptEnd < 0) {
            scriptEnd = html.length();
        }
        String nuxtScript = html.substring(start, scriptEnd);

        Matcher paramMatcher = NUXT_PARAMS_PATTERN.matcher(nuxtScript);
        if (!paramMatcher.find()) {
            throw new IllegalArgumentException("未解析到 NUXT 参数列表");
        }
        String paramsRaw = paramMatcher.group(1);
        int bodyStart = paramMatcher.end();

        int invokeStart = nuxtScript.lastIndexOf("}(");
        if (invokeStart < 0 || invokeStart <= bodyStart) {
            throw new IllegalArgumentException("未解析到 NUXT 调用参数");
        }
        int argsEnd = nuxtScript.lastIndexOf("));");
        if (argsEnd < 0 || argsEnd <= invokeStart + 2) {
            argsEnd = nuxtScript.lastIndexOf(");");
        }
        if (argsEnd < 0 || argsEnd <= invokeStart + 2) {
            throw new IllegalArgumentException("未解析到 NUXT 参数结束位置");
        }

        String body = nuxtScript.substring(bodyStart, invokeStart);
        String argsRaw = nuxtScript.substring(invokeStart + 2, argsEnd);

        Map<String, String> symbolMap = buildSymbolMap(paramsRaw, argsRaw);
        List<Row> rows = new ArrayList<>();

        Matcher m = ISSUE_AWARR_PATTERN.matcher(body);
        while (m.find()) {
            String issue = m.group(1);
            if (!isNewIssue(issue, minIssueExclusive)) {
                continue;
            }
            String awArrRaw = m.group(2);
            String[] digits = resolveAwArrDigits(awArrRaw, symbolMap);
            if (digits != null) {
                rows.add(new Row(issue, digits));
            }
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

    private static Map<String, String> buildSymbolMap(String paramsRaw, String argsRaw) {
        String[] params = paramsRaw.split(",");
        List<String> args = splitTopLevelArgs(argsRaw);
        Map<String, String> map = new HashMap<>();

        int n = Math.min(params.length, args.size());
        for (int i = 0; i < n; i++) {
            String p = params[i].trim();
            String arg = args.get(i).trim();
            if (p.isEmpty()) {
                continue;
            }
            map.put(p, evalLiteral(arg));
        }
        return map;
    }

    private static List<String> splitTopLevelArgs(String s) {
        List<String> out = new ArrayList<>();
        StringBuilder cur = new StringBuilder();
        boolean inStr = false;
        char quote = 0;
        boolean escaped = false;

        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (inStr) {
                cur.append(ch);
                if (escaped) {
                    escaped = false;
                } else if (ch == '\\') {
                    escaped = true;
                } else if (ch == quote) {
                    inStr = false;
                }
            } else {
                if (ch == '\'' || ch == '\"') {
                    inStr = true;
                    quote = ch;
                    cur.append(ch);
                } else if (ch == ',') {
                    out.add(cur.toString());
                    cur.setLength(0);
                } else {
                    cur.append(ch);
                }
            }
        }
        if (cur.length() > 0) {
            out.add(cur.toString());
        }
        return out;
    }

    private static String evalLiteral(String token) {
        String t = token.trim();
        if (t.equals("null")) {
            return "";
        }
        if (t.equals("true") || t.equals("false")) {
            return t;
        }
        if ((t.startsWith("\"") && t.endsWith("\"")) || (t.startsWith("'") && t.endsWith("'"))) {
            return unescapeJsString(t.substring(1, t.length() - 1));
        }
        return t;
    }

    private static String unescapeJsString(String s) {
        StringBuilder out = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (ch == '\\' && i + 1 < s.length()) {
                char next = s.charAt(i + 1);
                switch (next) {
                    case 'n' -> {
                        out.append('\n');
                        i++;
                    }
                    case 'r' -> {
                        out.append('\r');
                        i++;
                    }
                    case 't' -> {
                        out.append('\t');
                        i++;
                    }
                    case '\\' -> {
                        out.append('\\');
                        i++;
                    }
                    case '\"' -> {
                        out.append('\"');
                        i++;
                    }
                    case '\'' -> {
                        out.append('\'');
                        i++;
                    }
                    case 'u' -> {
                        if (i + 5 < s.length()) {
                            String hex = s.substring(i + 2, i + 6);
                            try {
                                out.append((char) Integer.parseInt(hex, 16));
                                i += 5;
                            } catch (NumberFormatException ex) {
                                out.append(ch);
                            }
                        } else {
                            out.append(ch);
                        }
                    }
                    default -> out.append(next);
                }
            } else {
                out.append(ch);
            }
        }
        return out.toString();
    }

    private static String[] resolveAwArrDigits(String awArrRaw, Map<String, String> symbolMap) {
        String[] parts = awArrRaw.split(",");
        if (parts.length != 5) {
            return null;
        }

        String[] digits = new String[5];
        for (int i = 0; i < 5; i++) {
            String token = parts[i].trim();
            String value;
            if ((token.startsWith("\"") && token.endsWith("\"")) || (token.startsWith("'") && token.endsWith("'"))) {
                value = unescapeJsString(token.substring(1, token.length() - 1));
            } else {
                value = symbolMap.getOrDefault(token, token);
            }
            if (!value.matches("\\d")) {
                return null;
            }
            digits[i] = value;
        }
        return digits;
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

            String[] digits = new String[5];
            digits[0] = values.getOrDefault("B", "");
            digits[1] = values.getOrDefault("C", "");
            digits[2] = values.getOrDefault("D", "");
            digits[3] = values.getOrDefault("E", "");
            digits[4] = values.getOrDefault("F", "");
            rows.add(new Row(issue, digits));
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
                    <sheet name="排列五结果" sheetId="1" r:id="rId1"/>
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
        for (int i = 0; i < HEADER_TITLES.length; i++) {
            appendInlineStrCell(sb, toColumn(i), rowNum, HEADER_TITLES[i]);
        }
        sb.append("</row>");

        for (Row row : rows) {
            rowNum++;
            sb.append("<row r=\"").append(rowNum).append("\">");
            appendInlineStrCell(sb, "A", rowNum, row.issue);
            for (int i = 0; i < 5; i++) {
                appendInlineStrCell(sb, toColumn(i + 1), rowNum, row.digits[i]);
            }

            int colIndex = 6;
            for (int[] p : PAIRS) {
                int left = row.digits[p[0]].charAt(0) - '0';
                int right = row.digits[p[1]].charAt(0) - '0';
                appendInlineStrCell(sb, toColumn(colIndex++), rowNum, String.valueOf(left + right));
                appendInlineStrCell(sb, toColumn(colIndex++), rowNum, String.valueOf(Math.abs(left - right)));
            }
            sb.append("</row>");
        }

        sb.append("""
                  </sheetData>
                </worksheet>
                """);
        return sb.toString();
    }

    private static String toColumn(int zeroBasedIndex) {
        return String.valueOf((char) ('A' + zeroBasedIndex));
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
