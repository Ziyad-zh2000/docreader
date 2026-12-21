package com.myapps.docreader;

import org.apache.poi.hwpf.HWPFDocument;
import org.apache.poi.hwpf.HWPFDocumentCore;
import org.apache.poi.hwpf.converter.HtmlDocumentFacade;
import org.apache.poi.hwpf.converter.WordToHtmlConverter;
import org.apache.poi.hwpf.converter.WordToHtmlUtils;
import org.apache.poi.hwpf.model.Colorref;
import org.apache.poi.hwpf.usermodel.CharacterRun;
import org.apache.poi.hwpf.usermodel.Paragraph;
import org.apache.poi.hwpf.usermodel.Range;
import org.apache.poi.hwpf.usermodel.Section;
import org.apache.poi.hwpf.usermodel.ShadingDescriptor;
import org.apache.poi.hwpf.usermodel.Table;
import org.apache.poi.hwpf.usermodel.TableCell;
import org.apache.poi.hwpf.usermodel.TableProperties;
import org.apache.poi.hwpf.usermodel.TableRow;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;

import java.io.InputStream;
import java.lang.reflect.Field;
import org.apache.commons.codec.binary.Base64;
import java.util.Locale;

import javax.xml.parsers.DocumentBuilderFactory;

/**
 * Word 97-2003 (.doc) to HTML, keeping the layout: tables (nested, merged cells, widths,
 * borders, shading), right-to-left paragraphs and tables, fonts, sizes, colors, pictures.
 * Built on Apache POI's converter, with the parts it leaves out added here.
 * Output: a <style> block and a <div class="wdoc"> page, class names prefixed "wd-".
 */
public final class DocHtml {

    private DocHtml() {}

    public static String convert(InputStream in) throws Exception {
        HWPFDocument doc = new HWPFDocument(in);
        Document dom = DocumentBuilderFactory.newInstance().newDocumentBuilder().newDocument();
        Converter c = new Converter(dom);
        c.setPicturesManager((content, type, name, w, h) -> {
            String mime = type == null ? null : type.getMime();
            if (mime == null || !(mime.startsWith("image/png") || mime.startsWith("image/jpeg")
                    || mime.startsWith("image/gif") || mime.startsWith("image/bmp"))) return null;
            return "data:" + mime + ";base64," + Base64.encodeBase64String(content);
        });
        c.processDocument(doc);

        // text boxes are not placed by the converter: keep their text at the end
        try {
            Range tb = doc.getMainTextboxRange();
            if (tb != null && tb.text().trim().length() > 0) {
                Element box = dom.createElement("div");
                box.setAttribute("class", "wd-textboxes");
                c.addRange(doc, box, tb);
                c.body().appendChild(box);
            }
        } catch (Throwable ignored) {}

        // page geometry of the first section (twips)
        Section s = doc.getRange().getSection(0);
        double pw = s.getPageWidth() / 1440.0, ml = s.getMarginLeft() / 1440.0, mr = s.getMarginRight() / 1440.0;
        double mt = s.getMarginTop() / 1440.0, mb = s.getMarginBottom() / 1440.0;
        if (pw < 2 || pw > 30) { pw = 8.27; ml = mr = 1; }

        StringBuilder out = new StringBuilder(64 * 1024);
        out.append("<style>");
        Node styleNode = dom.getElementsByTagName("style").item(0);
        if (styleNode != null) out.append(prefixCss(styleNode.getTextContent()));
        out.append("</style>");
        out.append(String.format(Locale.US,
                "<div class=\"wdoc\" dir=\"%s\" style=\"width:%.3fin;padding:%.3fin %.3fin %.3fin %.3fin\">",
                c.rtlDoc ? "rtl" : "ltr", pw, mt, mr, mb, ml));
        for (Node n = c.body().getFirstChild(); n != null; n = n.getNextSibling()) write(n, out);
        out.append("</div>");
        return out.toString();
    }

    /* ---------- converter with the missing parts ---------- */

    static final class Converter extends WordToHtmlConverter {
        final HtmlDocumentFacade facade;
        boolean rtlDoc;
        int rtlParas, ltrParas;

        Converter(Document d) {
            this(new HtmlDocumentFacade(d));
        }

        private Converter(HtmlDocumentFacade f) {
            super(f);
            facade = f;
        }

        Element body() { return facade.getBody(); }

        void addRange(HWPFDocumentCore doc, Element into, Range r) {
            processParagraphes(doc, into, r, Integer.MIN_VALUE);
        }

        private HWPFDocumentCore curDoc;
        private int spanCount;
        private int curIstd;

        @Override
        protected void processParagraph(HWPFDocumentCore doc, Element parent, int tableLevel,
                                        Paragraph p, String bulletText) {
            curDoc = doc;
            try { curIstd = p.getStyleIndex(); } catch (Throwable e) { curIstd = -1; }
            super.processParagraph(doc, parent, tableLevel, p, bulletText);
            Node last = parent.getLastChild();
            if (!(last instanceof Element)) return;
            Element pe = (Element) last;
            boolean bidi = false;
            try { bidi = p.getProps().getFBiDi(); } catch (Throwable ignored) {}
            if (bidi) rtlParas++; else ltrParas++;
            rtlDoc = rtlParas > ltrParas;
            pe.setAttribute("dir", bidi ? "rtl" : "ltr");
            StringBuilder st = new StringBuilder();
            String align = align(p, bidi);
            if (align != null) st.append("text-align:").append(align).append(';');
            String bg = null;
            try { bg = shading(p.getShading()); } catch (Throwable ignored) {}
            if (bg != null) st.append("background-color:").append(bg).append(';');
            if (st.length() > 0) pe.setAttribute("style", st.toString());
        }

        /*
         * Arabic text uses Word's "complex script" bold, italic, size and font (sprmCFBoldBi,
         * sprmCFItalicBi, sprmCHpsBi, sprmCFtcBi), which POI does not read. Apply them here.
         */
        @Override
        protected void outputCharacters(Element block, CharacterRun run, String text) {
            super.outputCharacters(block, run, text);
            Node last = block.getLastChild();
            if (!(last instanceof Element)) return;
            // a unique mark keeps POI from merging spans: its merge removes nodes in a way that
            // fails on Android's DOM (NullPointerException in removeChild). Not written out.
            ((Element) last).setAttribute("data-i", String.valueOf(++spanCount));
            try {
                Element span = (Element) last;
                Boolean rtlRun = toggle(run, (short) 0x085A, false);
                boolean cs = (rtlRun != null && rtlRun) || RTL.matcher(text).find();
                if (!cs) return;
                boolean styleBold = toggleStyle((short) 0x085C), styleItal = toggleStyle((short) 0x085D);
                Boolean b = toggle(run, (short) 0x085C, styleBold);
                Boolean i = toggle(run, (short) 0x085D, styleItal);
                Integer hps = operand(run, (short) 0x4A61);
                if (hps == null) hps = styleOperand((short) 0x4A61);
                Integer ftc = operand(run, (short) 0x4A5E);
                if (ftc == null) ftc = styleOperand((short) 0x4A5E);
                StringBuilder st = new StringBuilder();
                boolean bold = b != null ? b : styleBold;
                boolean ital = i != null ? i : styleItal;
                st.append(bold ? "font-weight:bold;" : "font-weight:normal;");
                st.append(ital ? "font-style:italic;" : "font-style:normal;");
                if (hps != null && hps > 0) st.append(String.format(Locale.US, "font-size:%.1fpt;", hps / 2.0));
                if (ftc != null && curDoc instanceof HWPFDocument) {
                    String f = ((HWPFDocument) curDoc).getFontTable().getMainFont(ftc);
                    if (f != null && !f.isEmpty()) st.append(fontFallback("font-family:" + f.replace("'", "").replace("\"", "") + ";"));
                }
                span.setAttribute("style", st.toString());
            } catch (Throwable ignored) {}
        }

        private static final java.util.regex.Pattern RTL = java.util.regex.Pattern.compile("[\\u0590-\\u08FF\\uFB1D-\\uFDFF\\uFE70-\\uFEFF]");
        private static Field chpxField;

        private static org.apache.poi.hwpf.sprm.SprmBuffer sprms(CharacterRun run) {
            try {
                if (chpxField == null) {
                    chpxField = CharacterRun.class.getDeclaredField("_chpx");
                    chpxField.setAccessible(true);
                }
                return (org.apache.poi.hwpf.sprm.SprmBuffer) chpxField.get(run);
            } catch (Throwable e) {
                return null;
            }
        }

        private static Integer operand(CharacterRun run, short op) {
            org.apache.poi.hwpf.sprm.SprmBuffer buf = sprms(run);
            if (buf == null) return null;
            Integer found = null;
            for (org.apache.poi.hwpf.sprm.SprmIterator it = buf.iterator(); it.hasNext(); ) {
                org.apache.poi.hwpf.sprm.SprmOperation o = it.next();
                if (opcodeOf(o) == op) found = o.getOperand();
            }
            return found;
        }

        // toggle properties: 0 off, 1 on, 0x80 as the style, 0x81 the opposite of the style
        private static Boolean toggle(CharacterRun run, short op, boolean style) {
            Integer v = operand(run, op);
            if (v == null) return null;
            switch (v & 0xFF) {
                case 0: return false;
                case 1: return true;
                case 0x80: return style;
                case 0x81: return !style;
                default: return null;
            }
        }

        // the value in the paragraph style or one of its base styles
        private Integer styleOperand(short op) {
            try {
                org.apache.poi.hwpf.model.StyleSheet ss = curDoc.getStyleSheet();
                int istd = curIstd;
                for (int depth = 0; depth < 8 && istd >= 0 && istd < ss.numStyles() && istd != 0x0FFF; depth++) {
                    org.apache.poi.hwpf.model.StyleDescription sd = ss.getStyleDescription(istd);
                    if (sd == null) break;
                    byte[] chpx = sd.getCHPX();
                    if (chpx != null) {
                        org.apache.poi.hwpf.sprm.SprmIterator it = new org.apache.poi.hwpf.sprm.SprmIterator(chpx, 0);
                        Integer found = null;
                        while (it.hasNext()) {
                            org.apache.poi.hwpf.sprm.SprmOperation o = it.next();
                            if (opcodeOf(o) == op) found = o.getOperand();
                        }
                        if (found != null) return found;
                    }
                    istd = sd.getBaseStyle();
                }
            } catch (Throwable ignored) {}
            return null;
        }

        private static short opcodeOf(org.apache.poi.hwpf.sprm.SprmOperation o) {
            byte[] b = o.toByteArray(); // starts with the 2-byte opcode
            return b.length < 2 ? 0 : (short) ((b[0] & 0xFF) | ((b[1] & 0xFF) << 8));
        }

        private boolean toggleStyle(short op) {
            Integer v = styleOperand(op);
            return v != null && (v & 0xFF) == 1;
        }

        // floating pictures: keep their size and float them to their side of the page
        @Override
        protected void processDrawnObject(HWPFDocument doc, CharacterRun run,
                                          org.apache.poi.hwpf.usermodel.OfficeDrawing d, String path, Element block) {
            if (path == null || path.isEmpty()) return;
            Element img = facade.getDocument().createElement("img");
            img.setAttribute("src", path);
            StringBuilder st = new StringBuilder("max-width:100%;");
            try {
                int w = d.getRectangleRight() - d.getRectangleLeft(), h = d.getRectangleBottom() - d.getRectangleTop();
                if (w > 0 && h > 0) st.append(String.format(Locale.US, "width:%.3fin;height:auto;aspect-ratio:%d/%d;", w / 1440.0, w, h));
                boolean right = d.getRectangleLeft() > 4000 || d.getHorizontalPositioning() == org.apache.poi.hwpf.usermodel.OfficeDrawing.HorizontalPositioning.RIGHT;
                st.append(right ? "float:right;margin:0 0 4px 8px;" : "float:left;margin:0 8px 4px 0;");
            } catch (Throwable ignored) {}
            img.setAttribute("style", st.toString());
            block.appendChild(img);
        }

        private static String align(Paragraph p, boolean bidi) {
            int raw, jc;
            try {
                raw = p.getJustification();               // as stored
                jc = p.getProps().getJustification();     // physical: 0 left, 2 right
            } catch (Throwable e) { return null; }
            switch (jc) {
                case 1: case 5: return "center";
                case 3: case 4: case 7: case 8: case 9: return "justify";
                case 2: return "right";
                default: return bidi && raw == 0 ? "right" : "left"; // 0 is "start" in a right-to-left paragraph
            }
        }

        @Override
        protected void processTable(HWPFDocumentCore doc, Element flow, Table table) {
            Element tbody = facade.getDocument().createElement("tbody");
            final int[] edges = edges(table);
            final int rows = table.numRows();
            boolean rtl = false;
            int tableWidth = 0, indent = 0, rowJc = 0;

            for (int r = 0; r < rows; r++) {
                TableRow row = table.getRow(r);
                TableProperties tap = tap(row);
                if (r == 0) {
                    Integer bidi = rowSprm(row, (short) 0x560B);
                    rtl = bidi != null && bidi != 0;
                    if (row.numCells() > 0) {
                        TableCell first = row.getCell(0), lastC = row.getCell(row.numCells() - 1);
                        tableWidth = lastC.getLeftEdge() + lastC.getWidth() - first.getLeftEdge();
                        indent = first.getLeftEdge();
                    }
                    try { rowJc = row.getRowJustification(); } catch (Throwable ignored) {}
                }
                Element tr = facade.getDocument().createElement("tr");
                StringBuilder rs = new StringBuilder();
                WordToHtmlUtils.addTableRowProperties(row, rs);
                if (rs.length() > 0) tr.setAttribute("style", rs.toString().replace("in;", "in;").replace("height:", "height:"));

                final int cells = row.numCells();
                String[] rowShd = rowShading(row);
                for (int c = 0; c < cells; c++) {
                    TableCell cell = row.getCell(c);
                    int span = colSpan(edges, cell);
                    if (cell.isVerticallyMerged() && !cell.isFirstVerticallyMerged()) continue;
                    if (cell.isMerged() && !cell.isFirstMerged()) continue;
                    if (span == 0) continue;
                    // old-style horizontal merge: the following "merged" cells join this one
                    for (int k = c + 1; cell.isFirstMerged() && k < cells && row.getCell(k).isMerged()
                            && !row.getCell(k).isFirstMerged(); k++) {
                        span += colSpan(edges, row.getCell(k));
                    }
                    Element td = facade.getDocument().createElement("td");
                    if (span > 1) td.setAttribute("colspan", String.valueOf(span));
                    int rowSpan = rowSpan(table, edges, r, cell);
                    if (rowSpan > 1) td.setAttribute("rowspan", String.valueOf(rowSpan));

                    StringBuilder cs = new StringBuilder();
                    WordToHtmlUtils.addTableCellProperties(row, cell, r == 0, r == rows - 1,
                            c == 0, c == cells - 1, cs);
                    String bg = rowShd != null && c < rowShd.length ? rowShd[c] : null;
                    if (bg != null) {
                        cs.append("background-color:").append(bg).append(';');
                        td.setAttribute("data-shd", bg.substring(1));
                    }
                    switch (cell.getVertAlign()) {
                        case 1: cs.append("vertical-align:middle;"); break;
                        case 2: cs.append("vertical-align:bottom;"); break;
                        default: cs.append("vertical-align:top;");
                    }
                    td.setAttribute("style", fixBorders(cs.toString()));

                    processParagraphes(doc, td, cell, table.getTableLevel());
                    if (!td.hasChildNodes()) td.appendChild(facade.createParagraph());
                    tr.appendChild(td);
                }
                tbody.appendChild(tr);
            }
            if (!tbody.hasChildNodes()) return;
            Element t = facade.getDocument().createElement("table");
            StringBuilder ts = new StringBuilder("border-collapse:collapse;");
            if (tableWidth > 0) ts.append(String.format(Locale.US, "width:%.3fin;", tableWidth / 1440.0));
            if (rowJc == 1) ts.append("margin-left:auto;margin-right:auto;");
            else if (indent != 0) ts.append(String.format(Locale.US, "margin-%s:%.3fin;", rtl ? "right" : "left", indent / 1440.0));
            t.setAttribute("style", ts.toString());
            t.setAttribute("dir", rtl ? "rtl" : "ltr");
            t.setAttribute("class", "wd-tbl");
            t.appendChild(tbody);
            flow.appendChild(t);
        }

        private static int[] edges(Table table) {
            java.util.TreeSet<Integer> set = new java.util.TreeSet<>();
            for (int r = 0; r < table.numRows(); r++) {
                TableRow row = table.getRow(r);
                for (int c = 0; c < row.numCells(); c++) {
                    TableCell cell = row.getCell(c);
                    set.add(cell.getLeftEdge());
                    set.add(cell.getLeftEdge() + cell.getWidth());
                }
            }
            int[] out = new int[set.size()];
            int i = 0;
            for (Integer v : set) out[i++] = v;
            return out;
        }

        private static int colSpan(int[] edges, TableCell cell) {
            int left = cell.getLeftEdge(), right = left + cell.getWidth();
            int n = 0;
            for (int i = 0; i < edges.length - 1; i++) if (edges[i] >= left && edges[i + 1] <= right) n++;
            return Math.max(n, cell.getWidth() > 0 ? 1 : 0);
        }

        private static int rowSpan(Table table, int[] edges, int r, TableCell cell) {
            if (!cell.isFirstVerticallyMerged()) return 1;
            int left = cell.getLeftEdge();
            int n = 1;
            for (int rr = r + 1; rr < table.numRows(); rr++) {
                TableRow row = table.getRow(rr);
                TableCell match = null;
                for (int c = 0; c < row.numCells(); c++) {
                    TableCell x = row.getCell(c);
                    if (Math.abs(x.getLeftEdge() - left) < 20) { match = x; break; }
                }
                if (match == null || !match.isVerticallyMerged() || match.isFirstVerticallyMerged()) break;
                n++;
            }
            return n;
        }

        private static Field rowPapxField;

        private static org.apache.poi.hwpf.sprm.SprmBuffer rowSprms(TableRow row) {
            try {
                if (rowPapxField == null) {
                    rowPapxField = TableRow.class.getDeclaredField("_papx");
                    rowPapxField.setAccessible(true);
                }
                return (org.apache.poi.hwpf.sprm.SprmBuffer) rowPapxField.get(row);
            } catch (Throwable e) {
                return null;
            }
        }

        private static org.apache.poi.hwpf.sprm.SprmOperation rowOp(TableRow row, short op) {
            org.apache.poi.hwpf.sprm.SprmBuffer buf = rowSprms(row);
            if (buf == null) return null;
            org.apache.poi.hwpf.sprm.SprmOperation found = null;
            try {
                for (org.apache.poi.hwpf.sprm.SprmIterator it = buf.iterator(); it.hasNext(); ) {
                    org.apache.poi.hwpf.sprm.SprmOperation o = it.next();
                    if (opcodeOf(o) == op) found = o;
                }
            } catch (Throwable ignored) {}
            return found;
        }

        private static Integer rowSprm(TableRow row, short op) {
            org.apache.poi.hwpf.sprm.SprmOperation o = rowOp(row, op);
            return o == null ? null : o.getOperand();
        }

        private static final int[] ICO = {-1, 0x000000, 0x0000FF, 0x00FFFF, 0x00FF00, 0xFF00FF, 0xFF0000, 0xFFFF00,
                0xFFFFFF, 0x000080, 0x008080, 0x008000, 0x800080, 0x800000, 0x808000, 0x808080, 0xC0C0C0};

        // cell shading: sprmTDefTableShd (+ cells 22..43 in sprmTDefTableShd2nd, 44..63 in 3rd), else the old 0xD609
        private static String[] rowShading(TableRow row) {
            try {
                java.util.ArrayList<String> out = new java.util.ArrayList<>();
                boolean any = false;
                for (short op : new short[]{(short) 0xD612, (short) 0xD616, (short) 0xD60D}) {
                    org.apache.poi.hwpf.sprm.SprmOperation o = rowOp(row, op);
                    if (o == null) { if (op == (short) 0xD612) break; else continue; }
                    any = true;
                    byte[] g = o.getGrpprl();
                    int off = o.getGrpprlOffset(), cb = o.size() - 3; // operand bytes, after the size byte
                    for (int i = 0; i + 10 <= cb; i += 10) {
                        int at = off + i;
                        int fore = le32(g, at), back = le32(g, at + 4), ipat = (g[at + 8] & 0xFF) | ((g[at + 9] & 0xFF) << 8);
                        out.add(shd(fore, back, ipat));
                    }
                }
                if (any) return out.toArray(new String[0]);
                org.apache.poi.hwpf.sprm.SprmOperation o = rowOp(row, (short) 0xD609);
                if (o == null) return null;
                byte[] g = o.getGrpprl();
                int off = o.getGrpprlOffset(), cb = o.size() - 3;
                for (int i = 0; i + 2 <= cb; i += 2) {
                    int v = (g[off + i] & 0xFF) | ((g[off + 1 + i] & 0xFF) << 8);
                    int fore = v & 0x1F, back = (v >> 5) & 0x1F, ipat = (v >> 10) & 0x3F;
                    int f = fore < ICO.length ? ICO[fore] : -1, b = back < ICO.length ? ICO[back] : -1;
                    out.add(shd(f < 0 ? 0xFF000000 : rgbToCref(f), b < 0 ? 0xFF000000 : rgbToCref(b), ipat));
                }
                return out.toArray(new String[0]);
            } catch (Throwable e) {
                return null;
            }
        }

        private static int rgbToCref(int rgb) {
            return ((rgb >> 16) & 0xFF) | (rgb & 0xFF00) | ((rgb & 0xFF) << 16);
        }

        private static int le32(byte[] g, int at) {
            return (g[at] & 0xFF) | ((g[at + 1] & 0xFF) << 8) | ((g[at + 2] & 0xFF) << 16) | ((g[at + 3] & 0xFF) << 24);
        }

        private static Field tapField;

        private static TableProperties tap(TableRow row) {
            try {
                if (tapField == null) {
                    tapField = TableRow.class.getDeclaredField("_tprops");
                    tapField.setAccessible(true);
                }
                return (TableProperties) tapField.get(row);
            } catch (Throwable e) {
                return null;
            }
        }

        // POI writes "thin solid" and names like "darkgray": draw them like Word (thin black lines)
        private static String fixBorders(String s) {
            return s.replace("thin solid darkgray", "0.5pt solid #000")
                    .replace("medium solid darkgray", "1.5pt solid #000");
        }
    }

    // COLORREF values (0x00BBGGRR, 0xFF000000 = auto), ipat = fill pattern
    static String shd(int fore, int back, int ipat) {
        boolean foreAuto = (fore & 0xFF000000) != 0, backAuto = (back & 0xFF000000) != 0;
        int color;
        if (ipat == 0) {           // clear: background only
            if (backAuto) return null;
            color = back;
        } else if (ipat == 1) {    // solid: the foreground covers everything
            color = foreAuto ? 0x000000 : fore;
        } else if (ipat >= 2 && ipat <= 13 || ipat >= 35 && ipat <= 62) {
            int pct = ipat <= 13 ? new int[]{0, 100, 5, 10, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90}[ipat]
                    : Math.round((ipat - 33) * 2.5f);
            int f = foreAuto ? 0x000000 : fore, b = backAuto ? 0xFFFFFF : back;
            int r = mix(f & 0xFF, b & 0xFF, pct), gg = mix((f >> 8) & 0xFF, (b >> 8) & 0xFF, pct), bb = mix((f >> 16) & 0xFF, (b >> 16) & 0xFF, pct);
            color = r | (gg << 8) | (bb << 16);
        } else {
            if (backAuto) return null;
            color = back;
        }
        int r = color & 0xFF, g = (color >> 8) & 0xFF, b = (color >> 16) & 0xFF;
        if (r == 255 && g == 255 && b == 255) return null;
        return String.format("#%02x%02x%02x", r, g, b);
    }

    private static int mix(int f, int b, int pct) {
        return Math.round(b + (f - b) * pct / 100f);
    }

    static String shading(ShadingDescriptor shd) {
        if (shd == null || shd.isEmpty()) return null;
        try {
            return shd(shd.getCvFore().getValue(), shd.getCvBack().getValue(), shd.getIpat());
        } catch (Throwable ignored) {}
        Colorref back = shd.getCvBack(), fore = shd.getCvFore();
        int ipat = shd.getIpat();
        Colorref use = null;
        if (ipat == 1 && fore != null && !fore.isEmpty()) use = fore; // solid fill uses the foreground
        else if (back != null && !back.isEmpty()) use = back;
        if (use == null) {
            if (ipat >= 2 && ipat <= 13) { // percentage patterns of black on white
                int[] pct = {0, 100, 5, 10, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90};
                int g = 255 - Math.round(255 * pct[ipat] / 100f);
                return String.format("#%02x%02x%02x", g, g, g);
            }
            return null;
        }
        int v = use.getValue();
        if ((v & 0xFF000000) == 0xFF000000) return null; // "auto"
        int r = v & 0xFF, g = (v >> 8) & 0xFF, b = (v >> 16) & 0xFF;
        if (r == 255 && g == 255 && b == 255) return null;
        return String.format("#%02x%02x%02x", r, g, b);
    }

    /* ---------- output ---------- */

    private static String prefixCss(String css) {
        // ".p1{...}" -> ".wdoc .wd-p1{...}"; the body rule becomes the page rule
        StringBuilder sb = new StringBuilder();
        for (String rule : css.split("\n")) {
            rule = rule.trim();
            if (rule.isEmpty()) continue;
            int brace = rule.indexOf('{');
            if (brace <= 0 || rule.charAt(0) != '.') continue;
            String name = rule.substring(1, brace).trim();
            String body = fontFallback(rule.substring(brace))
                    .replace("white-space-collapsing:preserve;", "")
                    .replace("hyphenate:auto;", "")
                    .replace("padding-start:", "padding-inline-start:")
                    .replace("padding-end:", "padding-inline-end:")
                    .replace("thin solid darkgray", "0.5pt solid #000")
                    .replace("medium solid darkgray", "1.5pt solid #000");
            if (name.matches("b\\d+")) continue; // body margins: the page sets its own padding
            sb.append(".wd-").append(name).append(body).append('\n');
        }
        return sb.toString();
    }

    // "font-family:Century Gothic;" -> "font-family:'Century Gothic',sans-serif;"
    static String fontFallback(String css) {
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("font-family:([^;'\"]+);").matcher(css);
        StringBuffer sb = new StringBuffer();
        while (m.find()) {
            String f = m.group(1).trim();
            String generic = f.matches("(?i).*(times|roman|serif|garamond|cambria|georgia|book|traditional arabic|simplified arabic|batang|mincho|song).*")
                    && !f.matches("(?i).*sans.*") ? "serif" : "sans-serif";
            m.appendReplacement(sb, java.util.regex.Matcher.quoteReplacement("font-family:'" + f + "'," + generic + ";"));
        }
        m.appendTail(sb);
        return sb.toString();
    }

    private static void write(Node n, StringBuilder out) {
        switch (n.getNodeType()) {
            case Node.TEXT_NODE:
                esc(symbols(n.getNodeValue()), out, false);
                return;
            case Node.ELEMENT_NODE:
                break;
            default:
                return;
        }
        Element e = (Element) n;
        String tag = e.getTagName().toLowerCase(Locale.ROOT);
        out.append('<').append(tag);
        NamedNodeMap attrs = e.getAttributes();
        for (int i = 0; i < attrs.getLength(); i++) {
            Node a = attrs.item(i);
            String name = a.getNodeName(), val = a.getNodeValue();
            if (name.equals("data-i")) continue;
            if (name.equals("class")) {
                StringBuilder cls = new StringBuilder();
                for (String c : val.trim().split("\\s+")) {
                    if (c.isEmpty()) continue;
                    if (cls.length() > 0) cls.append(' ');
                    cls.append(c.startsWith("wd") ? c : "wd-" + c);
                }
                val = cls.toString();
            }
            out.append(' ').append(name).append("=\"");
            esc(val, out, true);
            out.append('"');
        }
        if (tag.equals("img") || tag.equals("br")) { out.append('>'); return; }
        out.append('>');
        for (Node c = e.getFirstChild(); c != null; c = c.getNextSibling()) write(c, out);
        out.append("</").append(tag).append('>');
    }

    // Symbol / Wingdings bullets are private-use characters that phones cannot draw
    private static String symbols(String s) {
        if (s == null) return null;
        StringBuilder b = null;
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c >= '\uF000' && c <= '\uF0FF') {
                if (b == null) b = new StringBuilder(s.substring(0, i));
                switch (c) {
                    case '\uF0A7': b.append('\u25AA'); break;
                    case '\uF0D8': b.append('\u27A2'); break;
                    case '\uF076': b.append('\u2756'); break;
                    case '\uF0FC': b.append('\u2713'); break;
                    case '\uF06E': b.append('\u25A0'); break;
                    case '\uF071': b.append('\u2751'); break;
                    case '\uF0A8': b.append('\u25C6'); break;
                    case '\uF0E0': b.append('\u2794'); break;
                    case '\uF02D': b.append('\u2013'); break;
                    case '\uF06F': b.append('\u25CB'); break;
                    default: b.append('\u2022');
                }
            } else if (b != null) b.append(c);
        }
        return b == null ? s : b.toString();
    }

    private static void esc(String s, StringBuilder out, boolean attr) {
        if (s == null) return;
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&': out.append("&amp;"); break;
                case '<': out.append("&lt;"); break;
                case '>': out.append("&gt;"); break;
                case '"': if (attr) out.append("&quot;"); else out.append(ch); break;
                default:
                    if (ch < 0x20 && ch != '\n' && ch != '\t') { /* control characters */ }
                    else out.append(ch);
            }
        }
    }
}
