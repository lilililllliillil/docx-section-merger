package com.docxmerger.normalizer;

import org.apache.poi.xwpf.usermodel.*;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.util.HeadingNumberingFixer;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 文档规范化工具：针对“层级只存在于被展平 TOC 域、正文标题无可靠结构”的文档。
 *
 * 思路：
 *  1. 解析被展平的目录（TOC）条目 —— 它是文档中唯一干净、完整的大纲，
 *     包含 (编号, 标题, 层级)。支持数字编号(1.1. / 3.4.1.1.) 与中文章(第一章)。
 *  2. 按标题文本，在正文段落中顺序匹配（重名标题按出现次序分配不同编号）。
 *  3. 为匹配到的正文段落套用真实 Heading1~9 样式与 outlineLvl，并改写为规范
 *     “编号. 标题”文本，使现有合并/重编号工具可正常工作。
 *
 * 说明：TOC 条目本身（带 TAB+页码）保持不动，合并工具会自动排除它们。
 */
public class DocxNormalizer {

    /** 数字编号 TOC 条目（传统：章节号. 标题\t页码） */
    private static final Pattern TOC_NUMERIC = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    /** 数字编号 TOC 条目（空格分隔页码：章节号. 标题 页码） */
    private static final Pattern TOC_NUMERIC_SPACE = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)[\\s\\t]+\\d+\\s*$");
    /** 数字编号 TOC 条目（点前导符：章节号. 标题....页码） */
    private static final Pattern TOC_NUMERIC_DOTS = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\.{3,}\\d+\\s*$");
    /** 数字编号 TOC 条目（页码前缀：页码 章节号. 标题，大文件常见） */
    private static final Pattern TOC_NUMERIC_PAGE_FIRST = Pattern.compile("^\\d+[\\s\\t]+(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)$");
    /** 数字编号 TOC 条目（页码直接粘连标题末尾、无空格/制表符，中文模板常见）：
     *  如 "2.1. 项目建设目标5"、"3.1.1. 项目背景8" —— 编号 + 标题 + 直接相连的页码数字。
     *  真实章节标题不会以纯数字页码结尾（如 "3.1 设计原则"），故借此区分；与
     *  ElementCopier.isTocEntryText 规则 #4 一致。放在最后作为兜底，优先让带分隔符的
     *  精确模式（TAB/空格/点前导符）命中。 */
    private static final Pattern TOC_NUMERIC_ATTACHED = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+(.+?)\\d{1,4}$");
    /** 中文章 TOC 条目：第一章 引言\t4 */
    private static final Pattern TOC_CHINESE = Pattern.compile("^第([一二三四五六七八九十]+)章\\s+(.+?)\\t\\d+\\s*$");
    /** 数字编号 TOC 条目（仅章号+标题、无页码后缀，部分简短 TOC 省略页码）：
     *  如 "2.修改历史"。作为数字最后的兜底（ATTACHED 之后、CHINESE 之前），
     *  仅作用于已识别为 TOC 的条目（parseTocEntry 只被 TOC 检测命中后调用），
     *  不会误伤正文标题；页码型条目已由前面的精确模式先行命中，不会落到此处。 */
    private static final Pattern TOC_NUMERIC_PLAIN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s*(.+)$");
    /** 正文里可能自带的前导编号（无末尾点也算）：2.4.2 各层级... */
    private static final Pattern LEADING_NUM = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+");
    /** 正文里可能自带的前导中文章：第一章 引言 */
    private static final Pattern LEADING_CHINESE = Pattern.compile("^第[一二三四五六七八九十]+章\\s+");
    /** TOC 条目最大长度，避免误把正文当目录 */
    private static final int TOC_MAX_LENGTH = 200;

    static class TocItem {
        String number;   // 规范编号，如 "3.4.1.1" 或 "1"(中文章转阿拉伯)
        String title;    // 标题文本
        int level;       // 层级 1-9
        String normTitle; // 归一化标题（用于匹配）
    }

    public static void normalize(String inPath, String outPath) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(inPath))) {
            normalizeDocument(doc);
            try (FileOutputStream fos = new FileOutputStream(outPath)) {
                doc.write(fos);
            }
            System.out.println("[DocxNormalizer] 已规范化 -> " + outPath);
        }
    }

    /**
     * 内存版规范化：对已在内存中打开的文档执行 TOC 大纲解析与标题套用，
     * 不读写文件。供合并流程「--normalize-sources」按需规范化源文档使用。
     */
    public static void normalize(XWPFDocument doc) throws Exception {
        normalizeDocument(doc);
    }

    private static void normalizeDocument(XWPFDocument doc) {
        List<IBodyElement> elements = doc.getBodyElements();

        // ---- 1. 解析 TOC 大纲 ----
        List<TocItem> toc = new ArrayList<>();
        Set<Integer> tocIndices = new HashSet<>();
        for (int i = 0; i < elements.size(); i++) {
            if (!(elements.get(i) instanceof XWPFParagraph)) continue;
            XWPFParagraph p = (XWPFParagraph) elements.get(i);
            String t = p.getText().trim();
            TocItem it = parseTocEntry(t);
            if (it != null) {
                toc.add(it);
                tocIndices.add(i);
            }
        }

        // 标题 -> 有序 TOC 项列表（处理重名，如“硬件环境”）
        Map<String, List<TocItem>> byTitle = new LinkedHashMap<>();
        for (TocItem it : toc) {
            byTitle.computeIfAbsent(it.normTitle, k -> new ArrayList<>()).add(it);
        }
        Map<String, Integer> cursor = new HashMap<>();

        // ---- 2. 顺序匹配正文段落 ----
        int matched = 0;
        for (int i = 0; i < elements.size(); i++) {
            if (tocIndices.contains(i)) continue;            // 跳过 TOC 条目
            if (!(elements.get(i) instanceof XWPFParagraph)) continue;
            XWPFParagraph p = (XWPFParagraph) elements.get(i);
            // 已是真实标题（带 Heading 命名样式或 outlineLvl）的段落本身结构完整，
            // 直接保留，不再套用 TOC 大纲——否则在“目录与正文编号不一致”的病理文档上，
            // 会按错乱的 TOC 编号改写正文，导致正文编号被污染（如 3.5.x 被改成 3.10.x）。
            if (HeadingDetector.isRealHeading(p)) continue;
            String t = p.getText().trim();
            if (t.isEmpty()) continue;
            if (parseTocEntry(t) != null) continue;          // 本身是 TOC 条目也跳过

            String norm = normalizeTitle(stripLeading(p.getText().trim()));
            List<TocItem> cands = byTitle.get(norm);
            if (cands != null) {
                int idx = cursor.getOrDefault(norm, 0);
                if (idx < cands.size()) {
                    TocItem it = cands.get(idx);
                    cursor.put(norm, idx + 1);
                    applyHeading(p, it);
                    matched++;
                }
            }
        }

        // 规范化后标题编号写在文本里；若 heading 样式仍挂 w:numPr（列表自动编号），
        // 打开时会与文本编号叠加成“双重编号”。修复：对“文本含编号的标题”关闭其继承的
        // 列表自动编号（段落级 numId=0），保留 outlineLvl（导航大纲不受影响）。
        HeadingNumberingFixer.fix(doc);

        System.out.println("[DocxNormalizer] TOC条目=" + toc.size()
                + " 正文标题匹配并规范化=" + matched);
    }

    /** 解析一行文本是否为 TOC 条目，返回 TocItem（含规范编号/标题/层级） */
    private static TocItem parseTocEntry(String text) {
        if (text == null) return null;
        String t = text.trim();
        if (t.length() > TOC_MAX_LENGTH) return null;

        Matcher m = TOC_NUMERIC.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        m = TOC_NUMERIC_SPACE.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        m = TOC_NUMERIC_DOTS.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        m = TOC_NUMERIC_PAGE_FIRST.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        m = TOC_NUMERIC_ATTACHED.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        m = TOC_NUMERIC_PLAIN.matcher(t);
        if (m.find()) {
            return buildTocItem(m.group(1), m.group(2).trim());
        }
        Matcher c = TOC_CHINESE.matcher(t);
        if (c.find()) {
            TocItem it = new TocItem();
            it.number = String.valueOf(chineseToArabic(c.group(1)));
            it.title = c.group(2).trim();
            it.level = 1;
            it.normTitle = normalizeTitle(it.title);
            return it;
        }
        return null;
    }

    private static TocItem buildTocItem(String number, String title) {
        TocItem it = new TocItem();
        it.number = number;
        it.title = title;
        it.level = number.split("\\.").length;
        it.normTitle = normalizeTitle(title);
        return it.level >= 1 && it.level <= 9 ? it : null;
    }

    /** 为正文段落套用 outlineLvl，并重写文本为“编号. 标题”；尽量保留源文档原有标题样式 */
    public static void applyHeading(XWPFParagraph p, TocItem it) {
        // 保留源文档原有标题样式（不强制改写为标准 HeadingN），仅补 outlineLvl，
        // 以免覆盖掉原样式上挂载的装饰（如方块/对钩等列表符号依赖的样式）。
        try {
            CTP ctp = p.getCTP();
            if (!ctp.isSetPPr()) ctp.addNewPPr();
            CTPPr pPr = ctp.getPPr();
            if (!pPr.isSetPStyle()) {
                p.setStyle("Heading" + it.level);
            }
            CTDecimalNumber ol = pPr.isSetOutlineLvl() ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
            ol.setVal(BigInteger.valueOf(it.level - 1));
        } catch (Exception ignored) {}
        updateHeadingText(p, it.number + ". " + it.title, it.title);
    }

    /**
     * 流式规范化复用入口：在已重建的片段 {@link XWPFParagraph} 上套用与整篇
     * {@link #normalize(XWPFDocument)} 完全一致的标题结构化逻辑（pStyle/outlineLvl/文本改写），
     * 便于 {@code StreamingSourceExtractor} 在片段 DOM 上就地规范化被合并章节，避免整篇打开源 DOM。
     */
    public static void applyHeading(XWPFParagraph p, String number, String title, int level) {
        TocItem it = new TocItem();
        it.number = number;
        it.title = title;
        it.level = level;
        applyHeading(p, it);
    }

    /**
     * 保留原有 run 结构（含方块/对钩等前导装饰 run），仅把标题文本所在 run 更新为带编号的文本。
     *
     * 修复“软件环境环境”式重复：标题文本常跨多个 run 存储（如 run1="软件"、run2="环境"）。
     * 旧实现只改写“包含标题”的第一个 run、却把后续残留 run（"环境"）留下，造成重复。
     * 现改为：定位标题起始 run，将该 run 起始偏移之前的内容（前导装饰）保留，
     * 其后整体替换为 fullText，并清空所有后续 run，从而彻底消除残留重复。
     */
    private static void updateHeadingText(XWPFParagraph p, String fullText, String title) {
        List<XWPFRun> runs = p.getRuns();
        if (runs.isEmpty()) {
            XWPFRun r = p.createRun();
            r.setText(fullText);
            return;
        }

        // 拼接全部 run 文本，记录每个 run 的起始字符偏移
        StringBuilder sb = new StringBuilder();
        List<Integer> starts = new ArrayList<>();
        for (XWPFRun r : runs) {
            String rt = r.getText(0);
            if (rt == null) rt = "";
            starts.add(sb.length());
            sb.append(rt);
        }
        String all = sb.toString();
        int s = (title != null) ? all.indexOf(title) : -1;

        if (s < 0) {
            // 标题未在 run 文本中出现（极端情况）：用第一个 run 承载 fullText，清空其余
            runs.get(0).setText(fullText, 0);
            for (int i = 1; i < runs.size(); i++) runs.get(i).setText("", 0);
            return;
        }

        // 找到包含标题起始偏移的 run
        int startRun = 0;
        for (int i = 0; i < runs.size(); i++) {
            int runEnd = (i + 1 < starts.size()) ? starts.get(i + 1) : all.length();
            if (s >= starts.get(i) && s < runEnd) {
                startRun = i;
                break;
            }
            startRun = i; // 兜底：title 跨 run 时落在末尾
        }

        XWPFRun target = runs.get(startRun);
        String rt = target.getText(0);
        if (rt == null) rt = "";
        int startOff = s - starts.get(startRun);
        String before = (startOff > 0 && startOff <= rt.length()) ? rt.substring(0, startOff) : "";
        target.setText(before + fullText, 0);
        // 清空起始 run 之后的所有 run，避免残留旧标题文本造成重复
        for (int i = startRun + 1; i < runs.size(); i++) {
            runs.get(i).setText("", 0);
        }
    }

    /** 去掉正文里自带的前导编号/中文章，只留标题 */
    private static String stripLeading(String text) {
        String t = text.trim();
        Matcher n = LEADING_NUM.matcher(t);
        if (n.find()) t = t.substring(n.end());
        Matcher c = LEADING_CHINESE.matcher(t);
        if (c.find()) t = t.substring(c.end());
        return t.trim();
    }

    private static String normalizeTitle(String title) {
        return title.trim().replaceAll("\\s+", " ");
    }

    private static int chineseToArabic(String cn) {
        Map<String, Integer> map = new HashMap<>();
        map.put("一", 1); map.put("二", 2); map.put("三", 3); map.put("四", 4);
        map.put("五", 5); map.put("六", 6); map.put("七", 7); map.put("八", 8);
        map.put("九", 9); map.put("十", 10);
        if (cn.length() == 1) return map.getOrDefault(cn, 1);
        // 十一~十九
        if (cn.startsWith("十")) return 10 + map.getOrDefault(cn.substring(1), 0);
        if (cn.endsWith("十")) return map.getOrDefault(cn.substring(0, 1), 1) * 10;
        return map.getOrDefault(cn.substring(0, 1), 1) * 10 + map.getOrDefault(cn.substring(1), 0);
    }

    public static void main(String[] args) throws Exception {
        if (args.length < 2) {
            System.err.println("用法: DocxNormalizer <输入.docx> <输出.docx>");
            System.exit(1);
        }
        normalize(args[0], args[1]);
    }
}
