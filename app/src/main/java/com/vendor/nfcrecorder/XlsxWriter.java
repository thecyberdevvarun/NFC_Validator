package com.vendor.nfcrecorder;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Minimal .xlsx writer (no external libraries).
 * One sheet per date. Each record is: {dateTime, innerValue, innerMac, outerValue, outerMac, status}.
 * Sr. No. is generated per sheet (1, 2, 3 ... for that date).
 */
final class XlsxWriter {
    static final String[] HEADERS = {
            "Sr. No.", "DateTime", "Inner NFC Value", "Inner NFC MAC",
            "Outer NFC Value", "Outer NFC MAC", "Status"};
    private static final int[] WIDTHS = {8, 21, 24, 24, 24, 24, 14};
    private static final String NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String XML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    // cell style ids (see styles.xml below)
    private static final int S_DEFAULT = 0, S_HEADER = 1, S_CENTER = 2, S_OK = 3, S_BAD = 4;

    private XlsxWriter() { }

    /** sheets: sheet name (the date) -> records of that date. Iteration order = tab order. */
    static byte[] build(Map<String, List<String[]>> sheets) throws IOException {
        List<String> names = new ArrayList<>(sheets.keySet());
        if (names.isEmpty()) throw new IOException("At least one sheet is required.");
        int active = names.size() - 1; // open on the newest date

        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(bytes)) {
            put(zip, "[Content_Types].xml", contentTypes(names.size()));
            put(zip, "_rels/.rels", XML
                    + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"" + REL_NS + "/officeDocument\" Target=\"xl/workbook.xml\"/>"
                    + "</Relationships>");
            put(zip, "xl/workbook.xml", workbook(names, active));
            put(zip, "xl/_rels/workbook.xml.rels", workbookRels(names.size()));
            put(zip, "xl/styles.xml", styles());
            for (int i = 0; i < names.size(); i++) {
                put(zip, "xl/worksheets/sheet" + (i + 1) + ".xml",
                        sheet(sheets.get(names.get(i)), i == active));
            }
        }
        return bytes.toByteArray();
    }

    private static void put(ZipOutputStream zip, String name, String content) throws IOException {
        zip.putNextEntry(new ZipEntry(name));
        zip.write(content.getBytes(StandardCharsets.UTF_8));
        zip.closeEntry();
    }

    private static String contentTypes(int sheetCount) {
        StringBuilder sb = new StringBuilder(XML);
        sb.append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
        sb.append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
        sb.append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
        sb.append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
        sb.append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
        for (int i = 1; i <= sheetCount; i++) {
            sb.append("<Override PartName=\"/xl/worksheets/sheet").append(i)
                    .append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
        }
        return sb.append("</Types>").toString();
    }

    private static String workbook(List<String> names, int active) {
        StringBuilder sb = new StringBuilder(XML);
        sb.append("<workbook xmlns=\"").append(NS).append("\" xmlns:r=\"").append(REL_NS).append("\">");
        sb.append("<bookViews><workbookView activeTab=\"").append(active).append("\"/></bookViews><sheets>");
        for (int i = 0; i < names.size(); i++) {
            sb.append("<sheet name=\"").append(esc(names.get(i))).append("\" sheetId=\"").append(i + 1)
                    .append("\" r:id=\"rId").append(i + 1).append("\"/>");
        }
        return sb.append("</sheets></workbook>").toString();
    }

    private static String workbookRels(int sheetCount) {
        StringBuilder sb = new StringBuilder(XML);
        sb.append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (int i = 1; i <= sheetCount; i++) {
            sb.append("<Relationship Id=\"rId").append(i).append("\" Type=\"").append(REL_NS)
                    .append("/worksheet\" Target=\"worksheets/sheet").append(i).append(".xml\"/>");
        }
        sb.append("<Relationship Id=\"rId").append(sheetCount + 1).append("\" Type=\"").append(REL_NS)
                .append("/styles\" Target=\"styles.xml\"/>");
        return sb.append("</Relationships>").toString();
    }

    private static String styles() {
        return XML + "<styleSheet xmlns=\"" + NS + "\">"
                + "<fonts count=\"4\">"
                + "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"
                + "<font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font>"
                + "<font><b/><sz val=\"11\"/><color rgb=\"FF15803D\"/><name val=\"Calibri\"/></font>"
                + "<font><b/><sz val=\"11\"/><color rgb=\"FFB91C1C\"/><name val=\"Calibri\"/></font>"
                + "</fonts>"
                + "<fills count=\"3\">"
                + "<fill><patternFill patternType=\"none\"/></fill>"
                + "<fill><patternFill patternType=\"gray125\"/></fill>"
                + "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1D4ED8\"/><bgColor indexed=\"64\"/></patternFill></fill>"
                + "</fills>"
                + "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
                + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
                + "<cellXfs count=\"5\">"
                + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
                + "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"
                + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
                + "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
                + "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
                + "</cellXfs>"
                + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
                + "</styleSheet>";
    }

    private static String sheet(List<String[]> rows, boolean selected) {
        StringBuilder sb = new StringBuilder(XML);
        sb.append("<worksheet xmlns=\"").append(NS).append("\">");
        sb.append("<dimension ref=\"A1:G").append(rows.size() + 1).append("\"/>");
        sb.append("<sheetViews><sheetView workbookViewId=\"0\"").append(selected ? " tabSelected=\"1\"" : "").append(">")
                .append("<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>")
                .append("</sheetView></sheetViews>");
        sb.append("<sheetFormatPr defaultRowHeight=\"15\"/><cols>");
        for (int i = 0; i < WIDTHS.length; i++) {
            sb.append("<col min=\"").append(i + 1).append("\" max=\"").append(i + 1)
                    .append("\" width=\"").append(WIDTHS[i]).append("\" customWidth=\"1\"/>");
        }
        sb.append("</cols><sheetData>");

        sb.append("<row r=\"1\" ht=\"22\" customHeight=\"1\">");
        for (int c = 0; c < HEADERS.length; c++) text(sb, c, 1, HEADERS[c], S_HEADER);
        sb.append("</row>");

        int r = 2;
        for (String[] rec : rows) {
            sb.append("<row r=\"").append(r).append("\">");
            sb.append("<c r=\"A").append(r).append("\" s=\"").append(S_CENTER).append("\"><v>")
                    .append(r - 1).append("</v></c>");
            for (int c = 0; c < 5; c++) text(sb, c + 1, r, rec[c], S_DEFAULT);
            text(sb, 6, r, rec[5], "MATCHED".equals(rec[5]) ? S_OK : S_BAD);
            sb.append("</row>");
            r++;
        }
        return sb.append("</sheetData></worksheet>").toString();
    }

    // NFC values are 20 digits, so they are written as text (numbers would lose precision in Excel).
    private static void text(StringBuilder sb, int col, int row, String value, int style) {
        sb.append("<c r=\"").append((char) ('A' + col)).append(row).append("\" t=\"inlineStr\" s=\"")
                .append(style).append("\"><is><t xml:space=\"preserve\">")
                .append(esc(value == null ? "" : value)).append("</t></is></c>");
    }

    private static String esc(String s) {
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                .replace("\"", "&quot;").replace("'", "&apos;");
    }
}
