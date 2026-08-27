package com.docxmerger.extractor;

import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import javax.xml.stream.*;
import javax.xml.stream.events.Attribute;
import javax.xml.stream.events.EndElement;
import javax.xml.stream.events.StartElement;
import javax.xml.stream.events.XMLEvent;
import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.*;
import java.util.zip.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.util.HeadingNumberingFixer;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

/**
 * 流式源章节提取器（批处理版）。
 *
 * <p><b>动机：</b>合并时只从 243MB 源文档抽取十几个小章节，但 {@code new XWPFDocument(fis)}
 * 会把整篇 document.xml 解析成 XWPF DOM（峰值堆 ~1.9GB、源树构建 28.4s）。本类改为用 StAX
 * 顺序流式读 word/document.xml：</p>
 * <ul>
 *   <li><b>第 1 遍（定位，全源一次）：</b>边读边用栈严格复刻 {@code SectionTreeBuilder} 的标题/章节
 *       编号判定（含文本前缀提取、伪标题/列表项排除、real-heading 层级校正），一次性记录所有
 *       "目标章节" 在 body 中的 [起始, 结束) p·tbl·sdt 索引区间与祖先标题位置（不建任何 XWPF 对象）；</li>
 *   <li><b>第 2 遍（抽取，全源一次）：</b>仅抽取各目标区间内的元素原始 XML（片段），不碰区间外数十万段落；</li>
 *   <li>用 POI 的 OPCPackage 构建一个<b>极简 docx</b>：只含片段 body + 源样式/编号/脚注等小部件
 *       + 片段实际引用的内部关系（图片/内部超链接…），再用 {@code new XWPFDocument(...)} 打开。</li>
 * </ul>
 * <p>返回的仍是标准 {@code XWPFDocument}，因此 {@code ElementCopier} 与三个转移类<b>完全不用改</b>，
 * 仅源 DOM 体量从整篇降到片段，峰值堆与源树耗时大幅下降。任一环节失败抛出
 * {@code StreamingExtractException}，调用方应回退到 {@code new XWPFDocument(fis)}。</p>
 *
 * <p><b>为何批处理：</b>当前 MergeExecutor 对同一个源文件只整篇打开一次并缓存、供多条规则复用。
 * 若每条规则各自"两遍全文档扫描"，13 条规则将扫描 243MB 13 次，反而比整篇打开更慢。故本类以
 * {@code extractSections(源, 多个章节号)} 一次性定位+抽取该源文件所需的全部章节，与"整篇打开一次"的
 * 成本模型对等：都是"源侧一次性开销"，之后每条规则直接取已物化的片段。</p>
 */
public final class StreamingSourceExtractor {

    private static final Logger LOG = LoggerFactory.getLogger(StreamingSourceExtractor.class);

    private static final String NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String CT_DOCUMENT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
    private static final String REL_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    private static final String REL_NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    private static final String REL_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
    private static final String REL_ENDNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
    private static final String REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";

    /** 片段内引用的 r:id / r:embed（关系引用） */
    private static final Pattern RID_PATTERN = Pattern.compile("r:(?:id|embed)=\"([^\"]+)\"");

    // ---- 与 HeadingDetector 对齐的样式/文本模式 ----
    private static final Pattern HEADING_STYLE_PATTERN = Pattern.compile("(?i)(?:heading)\\s*(\\d)");
    private static final Pattern CHINESE_CHAPTER_PATTERN = Pattern.compile("^第[一二三四五六七八九十百零]+章\\s+");
    private static final Pattern NUMBERED_SECTION_PATTERN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+");
    private static final Pattern NUMBER_PREFIX_PATTERN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+(.*)$");
    private static final Pattern NUMBER_PREFIX_LOOSE_PATTERN = Pattern.compile("^(\\d[\\d\\.\\s]*\\d)(.*)$");

    // ---- 与 DocxLinter 对齐的误标判定阈值/信号（合并前预检流式化） ----
    /** 声明层级（detectLevel）≤ 该值且物理嵌套较深，视为可疑误标 */
    private static final int LINT_SHALLOW_DECL_LEVEL = 2;
    /** 物理嵌套深度 ≥ 该值才告警（避免误伤正常的同级小跳） */
    private static final int LINT_DEEP_NEST_THRESHOLD = 3;
    /** 文本长度超过该值（且非短章节标题）视为正文说明型标题 */
    private static final int LINT_LONG_TEXT_THRESHOLD = 12;

    /** 正文笔记型标题的文本信号：约束性措辞或句中标点 */
    private static final Pattern LINT_BODY_NOTE_HINT = Pattern.compile(
        "(符合|必须|应当|应该|需|如下|包括|例如|：|;|；|。|！|？|\\?|!|：)");

    /**
     * 小节标签关键词：正文内的小标题（如 "输入要素描述"、"功能描述"、"输出要素描述"、
     * "输入画面设计"）常含这些词。这类标签被标成浅层标题样式时，正是合并膨胀的隐患，
     * 应比纯正文更积极地识别为误标。不要包含过宽词（"功能""输入""输出"），以免误伤真实标题。
     */
    private static final String[] LINT_SUBLABEL_KEYWORDS = {
        "描述", "设计", "说明", "画面", "要素",
        "指标", "流程", "接口", "参数", "约束", "规则", "逻辑"
    };

    // ---- 与 DocxNormalizer 对齐的 TOC/规范化解析（整篇规范化流式化） ----
    /** 数字编号 TOC 条目（传统：章节号. 标题\t页码） */
    private static final Pattern NORM_TOC_NUMERIC = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    /** 数字编号 TOC 条目（空格分隔页码） */
    private static final Pattern NORM_TOC_NUMERIC_SPACE = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)[\\s\\t]+\\d+\\s*$");
    /** 数字编号 TOC 条目（点前导符） */
    private static final Pattern NORM_TOC_NUMERIC_DOTS = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\.{3,}\\d+\\s*$");
    /** 数字编号 TOC 条目（页码前缀，大文件常见） */
    private static final Pattern NORM_TOC_NUMERIC_PAGE_FIRST = Pattern.compile("^\\d+[\\s\\t]+(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)$");
    /** 中文章 TOC 条目：第一章 引言\t4 */
    private static final Pattern NORM_TOC_CHINESE = Pattern.compile("^第([一二三四五六七八九十]+)章\\s+(.+?)\\t\\d+\\s*$");
    /** 数字编号 TOC 条目（页码直接粘连标题末尾、无空格/制表符，中文模板常见）：
     *  如 "2.1. 项目建设目标5"。与 DocxNormalizer.TOC_NUMERIC_ATTACHED 对齐。 */
    private static final Pattern NORM_TOC_NUMERIC_ATTACHED = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+(.+?)\\d{1,4}$");
    /** 数字编号 TOC 条目（仅章号+标题、无页码后缀）：如 "2.修改历史"。
     *  与 DocxNormalizer.TOC_NUMERIC_PLAIN 对齐，作为数字最后的兜底。 */
    private static final Pattern NORM_TOC_NUMERIC_PLAIN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s*(.+)$");
    /** 正文里可能自带的前导编号（无末尾点也算） */
    private static final Pattern NORM_LEADING_NUM = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+");
    /** 正文里可能自带的前导中文章 */
    private static final Pattern NORM_LEADING_CHINESE = Pattern.compile("^第[一二三四五六七八九十]+章\\s+");
    /** TOC 条目最大长度，避免误把正文当目录 */
    private static final int NORM_TOC_MAX_LENGTH = 200;

    private StreamingSourceExtractor() {}

    /**
     * 提取源文档中指定编号的<b>单个</b>章节，返回只含该章节（含子孙）的极简 XWPFDocument。
     *
     * @throws StreamingExtractException 未定位到目标章节或任何定位/抽取/构建失败（调用方回退到整篇打开）
     */
    public static XWPFDocument extractSection(Path sourceFile, String sectionNumber) throws StreamingExtractException {
        Map<String, XWPFDocument> m = extractSections(sourceFile, Collections.singleton(sectionNumber));
        XWPFDocument d = m.get(sectionNumber);
        if (d == null) throw new StreamingExtractException("未定位到章节 " + sectionNumber);
        return d;
    }

    /**
     * 提取源文档中指定编号的<b>单个</b>章节（含合并前预检流式化降级），返回只含该章节的极简 XWPFDocument。
     *
     * @param mislabeledBodyIndices 由 {@link #lintSource} 计算的误标段落 body 序号；null 时跳过降级
     * @see #extractSections(Path, Collection, Set)
     */
    public static XWPFDocument extractSection(Path sourceFile, String sectionNumber,
                                              Set<Integer> mislabeledBodyIndices) throws StreamingExtractException {
        Map<String, XWPFDocument> m = extractSections(sourceFile, Collections.singleton(sectionNumber),
            mislabeledBodyIndices);
        XWPFDocument d = m.get(sectionNumber);
        if (d == null) throw new StreamingExtractException("未定位到章节 " + sectionNumber);
        return d;
    }

    /**
     * 批处理：从同一个源文档抽取多个目标章节，返回 章节号 -> 极简 XWPFDocument 的映射。
     * 仅对源文档做<b>两次</b>顺序流式扫描（定位一次 + 抽取一次），与"整篇打开一次"成本模型对等。
     *
     * @param wanted 目标章节编号集合（如 {"3.1.1.2.1","3.2.1.2.1.6.1"}）
     * @return 成功物化的章节映射；未定位到的章节不会出现（调用方对该规则回退到整篇打开）
     */
    public static Map<String, XWPFDocument> extractSections(Path sourceFile, Collection<String> wanted)
            throws StreamingExtractException {
        return extractSections(sourceFile, wanted, null);
    }

    /**
     * 批处理（含合并前预检流式化）：在抽取片段的同时，把 {@code mislabeledBodyIndices} 指向的
     * 误标正文标题段落就地降级为"正文文本"(outlineLvl=9)。等价 {@link #extractSections(Path, Collection, Set, boolean)}
     * 的 normalize=false 形态。
     *
     * @param wanted 目标章节编号集合
     * @param mislabeledBodyIndices 由 {@link #lintSource} 计算出的"误标正文标题"段落的 body 序号；
     *                              为 null 时跳过降级（等同未开启 lint）
     * @return 成功物化的章节映射
     */
    public static Map<String, XWPFDocument> extractSections(Path sourceFile, Collection<String> wanted,
                                                            Set<Integer> mislabeledBodyIndices)
            throws StreamingExtractException {
        return extractSections(sourceFile, wanted, mislabeledBodyIndices, false);
    }

    /**
     * 批处理（合并前预检降级 + 整篇规范化均流式化）：
     * <ul>
     *   <li> {@code mislabeledBodyIndices} 非空时，捕获的误标段落就地降级 outlineLvl=9（防章节膨胀）；</li>
     *   <li> {@code normalize} 为 true 时，基于流式 TOC 解析 + 全局顺序匹配，仅对被合并章节的
     *        正文标题段落套用真实 Heading 样式与 outlineLvl（等价 {@code DocxNormalizer.normalize}），
     *        且<b>不整篇打开源 DOM</b>——峰值堆从整篇 ~3.7GB 降到片段级 ~350MB。</li>
     * </ul>
     * 等价性：规范化采用"全局 cursor 顺序匹配"，即使只记录被合并章节的 apply，cursor 仍按全篇
     * 段落顺序推进，因此被合并章节的规范化结果与原整篇 {@code DocxNormalizer.normalize} 逐段一致。
     *
     * @param wanted 目标章节编号集合
     * @param mislabeledBodyIndices 误标正文标题段落 body 序号；null 时跳过降级
     * @param normalize 是否启用整篇规范化的流式等价（TOC 大纲重建 + 正文标题结构化）
     * @return 成功物化的章节映射
     */
    public static Map<String, XWPFDocument> extractSections(Path sourceFile, Collection<String> wanted,
                                                            Set<Integer> mislabeledBodyIndices, boolean normalize)
            throws StreamingExtractException {
        OPCPackage sourcePkg = null;
        try {
            sourcePkg = OPCPackage.open(sourceFile.toFile());
            PackagePart sourceDocPart = sourcePkg.getPartsByContentType(CT_DOCUMENT).iterator().next();

            StyleResolver resolver = StyleResolver.build(sourcePkg);
            Set<String> wantedSet = new LinkedHashSet<>(wanted);

            // 第 1 遍：定位所有目标章节（全源一次）
            Map<String, StreamNode> located;
            try (InputStream is = sourceDocPart.getInputStream()) {
                located = locateAllSections(is, wantedSet, resolver);
            }
            if (located.isEmpty()) {
                throw new StreamingExtractException("在源文档中未定位到任何目标章节: " + wantedSet);
            }
            LOG.info("[流式] 已定位 {} / {} 个目标章节", located.size(), wantedSet.size());

            // 整篇规范化（流式）：定位后计算"被合并章节的 body 序号并集"，再两遍扫描
            // （TOC 提取 + 全局顺序匹配）得到每个待规范化段落的 apply 映射（仅记录 wanted 章节）。
            Map<Integer, NormalizeApply> applyMap = null;
            if (normalize) {
                Set<Integer> wantedBodyIndices = new LinkedHashSet<>();
                for (StreamNode n : located.values()) {
                    if (n.endIndex > n.startIndex) {
                        for (int b = n.startIndex; b < n.endIndex; b++) wantedBodyIndices.add(b);
                    }
                }
                applyMap = scanNormalizeInStream(sourceDocPart, wantedBodyIndices, resolver);
                LOG.info("[流式Normalize] 源文档预检发现 {} 处待规范化正文标题（仅被合并章节）",
                    applyMap.size());
            }

            // 第 2 遍：抽取各目标区间的片段 XML（全源一次）；误标段落就地降级 outlineLvl=9；
            // capturedIndices 记录每个片段捕获元素的原 body 序号，供规范化时对齐片段 DOM 段落。
            Map<String, List<String>> fragments;
            Map<String, List<Integer>> capturedIndices = new LinkedHashMap<>();
            try (InputStream is = sourceDocPart.getInputStream()) {
                fragments = captureFragments(is, located, mislabeledBodyIndices, capturedIndices);
            }

            // 构建极简文档并在片段 DOM 上应用规范化（完全复用 DocxNormalizer.applyHeading）
            Map<String, XWPFDocument> result = new LinkedHashMap<>();
            for (Map.Entry<String, StreamNode> e : located.entrySet()) {
                List<String> fx = fragments.get(e.getKey());
                List<Integer> idxs = capturedIndices.get(e.getKey());
                if (fx == null || fx.isEmpty()) {
                    LOG.warn("[流式] 章节 {} 抽取到 0 个元素，跳过", e.getKey());
                    continue;
                }
                Set<String> rIds = new LinkedHashSet<>();
                for (String xml : fx) {
                    Matcher m = RID_PATTERN.matcher(xml);
                    while (m.find()) rIds.add(m.group(1));
                }
                XWPFDocument doc = buildMinimalDoc(sourceFile, sourcePkg, sourceDocPart, fx, rIds);
                // 整篇规范化流式化：按 body 序号对齐，在片段 DOM 上套用 Heading 样式 + outlineLvl + 改写文本，
                // 并片段内关闭双重编号（等价 DocxNormalizer.normalize 末尾的 HeadingNumberingFixer.fix）。
                if (applyMap != null && idxs != null) {
                    List<IBodyElement> els = doc.getBodyElements();
                    for (int k = 0; k < els.size() && k < idxs.size(); k++) {
                        int bi = idxs.get(k);
                        NormalizeApply ap = applyMap.get(bi);
                        if (ap != null && els.get(k) instanceof XWPFParagraph) {
                            DocxNormalizer.applyHeading((XWPFParagraph) els.get(k),
                                ap.number, ap.title, ap.level);
                        }
                    }
                    HeadingNumberingFixer.fix(doc);
                }
                result.put(e.getKey(), doc);
            }
            if (result.isEmpty()) {
                throw new StreamingExtractException("所有目标章节抽取均为空: " + wantedSet);
            }
            return result;
        } catch (StreamingExtractException e) {
            throw e;
        } catch (Exception e) {
            throw new StreamingExtractException("流式抽取失败: " + e.getMessage(), e);
        } finally {
            if (sourcePkg != null) {
                try { sourcePkg.close(); } catch (Exception ignore) {}
            }
        }
    }

    // ===================== 第 1 遍：定位全部目标章节 =====================

    /**
     * 顺序流式读 document.xml，严格复刻 {@code SectionTreeBuilder.processElement} 的栈式编号，
     * 一次性记录所有被请求章节的索引区间与祖先标题位置。不建任何 XWPF 对象。
     *
     * @return 章节号 -> 已定位节点（含 startIndex/endIndex/ancestorIndices/textNum）
     */
    private static Map<String, StreamNode> locateAllSections(InputStream docIs, Set<String> wanted, StyleResolver resolver)
            throws Exception {
        List<StreamNode> all = walkHeadings(docIs, resolver);
        Map<String, StreamNode> found = new LinkedHashMap<>();
        for (StreamNode n : all) {
            if (wanted.contains(n.number)) {
                found.put(n.number, n);
                LOG.debug("[流式] 定位章节 {} @ bodyIndex [{}, ?)", n.number, n.startIndex);
            }
        }
        return found;
    }

    /**
     * 诊断用：返回源文档中按文档顺序检测到的全部标题（章节号/层级/body 序号/文本）。
     * 用于与 {@code SectionTreeBuilder} 的标题序列逐一比对，定位检测逻辑分歧。
     */
    public static List<HeadRecord> scanAllHeadings(Path sourceFile) throws StreamingExtractException {
        OPCPackage pkg = null;
        try {
            pkg = OPCPackage.open(sourceFile.toFile());
            PackagePart docPart = pkg.getPartsByContentType(CT_DOCUMENT).iterator().next();
            StyleResolver resolver = StyleResolver.build(pkg);
            List<StreamNode> all = walkHeadings(docPart.getInputStream(), resolver);
            List<HeadRecord> recs = new ArrayList<>(all.size());
            for (StreamNode n : all) {
                recs.add(new HeadRecord(n.level, n.number, n.startIndex, n.text, n.realHeading));
            }
            return recs;
        } catch (StreamingExtractException e) {
            throw e;
        } catch (Exception e) {
            throw new StreamingExtractException("流式标题扫描失败: " + e.getMessage(), e);
        } finally {
            if (pkg != null) {
                try { pkg.close(); } catch (Exception ignore) {}
            }
        }
    }

    /** 诊断记录：一个被检测到的标题 */
    public static final class HeadRecord {
        public final int level;
        public final String number;
        public final int bodyIndex;
        public final String text;
        public final boolean realHeading;
        public HeadRecord(int level, String number, int bodyIndex, String text, boolean realHeading) {
            this.level = level; this.number = number; this.bodyIndex = bodyIndex;
            this.text = text; this.realHeading = realHeading;
        }
        @Override public String toString() {
            return "[" + level + "] " + number + " @b" + bodyIndex
                    + (realHeading ? " (real)" : " (text)") + "  " + text;
        }
    }

    /**
     * 顺序流式读 document.xml，复刻 {@code SectionTreeBuilder.processElement} 的栈式编号，
     * 返回文档顺序的全部标题节点（含 endIndex/ancestorIndices）。不建任何 XWPF 对象。
     */
    private static List<StreamNode> walkHeadings(InputStream docIs, StyleResolver resolver) throws Exception {
        XMLInputFactory inF = XMLInputFactory.newFactory();
        inF.setProperty(XMLInputFactory.IS_COALESCING, false);
        XMLEventReader reader = inF.createXMLEventReader(docIs);

        Deque<StreamNode> stack = new ArrayDeque<>();
        StreamNode root = new StreamNode(0, "", -1, true, "");
        stack.push(root);

        int[] lastRealLevel = {0};
        int bodyIndex = -1;
        boolean inBody = false;
        List<StreamNode> all = new ArrayList<>();

        while (reader.hasNext()) {
            XMLEvent ev = reader.nextEvent();
            if (!ev.isStartElement()) {
                if (ev.isEndElement()) {
                    String ln = localName(ev.asEndElement().getName());
                    if ("body".equals(ln)) {
                        // body 结束：所有仍未闭合的节点结束于 body 末尾
                        int end = bodyIndex + 1;
                        for (StreamNode n : stack) {
                            if (n.endIndex < 0) n.endIndex = end;
                        }
                    }
                }
                continue;
            }
            StartElement se = ev.asStartElement();
            String local = localName(se.getName());
            if (!inBody) {
                if ("body".equals(local)) inBody = true;
                continue;
            }
            if (!("p".equals(local) || "tbl".equals(local) || "sdt".equals(local))) {
                skipElement(reader); // 整体跳过 sectPr 等非内容元素，避免读其内部误判/误计数
                continue;
            }
            bodyIndex++;
            if (!"p".equals(local)) {
                // 表格/SDT 作为单一 body 元素，整体跳过其内部（不扫描内部段落，避免误判标题/误计数）
                skipElement(reader);
                continue;
            }

            ParaInfo info = scanParagraph(reader, se);
            int level = detectLevel(info, resolver);
            if (level <= 0) {
                continue; // 非标题（含 TOC、伪标题将在下方排除）
            }
            boolean realHeading = isRealHeading(info, resolver);

            // 伪标题（正文里带标题化格式的小节标签）：与 SectionTreeBuilder 一致，降级为当前章节正文，不入树
            if (!realHeading && isPseudoHeading(info, realHeading)) {
                continue;
            }
            // 列表项（非真实标题且层级浅于父章节）：归入当前章节正文，不入树
            if (!realHeading && level < stack.peek().level) {
                continue;
            }

            // real-heading 缺失时的层级校正（与 SectionTreeBuilder 一致）
            if (!realHeading && level <= lastRealLevel[0] && lastRealLevel[0] >= 2 && level >= 1) {
                level = Math.min(lastRealLevel[0] + 1, 9);
            }
            if (realHeading) {
                lastRealLevel[0] = level;
            }

            // 弹出同级/上级节点（它们被当前标题闭合）
            while (stack.size() > 1 && stack.peek().level >= level) {
                StreamNode popped = stack.pop();
                if (popped.endIndex < 0) popped.endIndex = bodyIndex;
            }
            StreamNode parent = stack.peek();
            int count = parent.childrenCount + 1;
            parent.childrenCount = count;
            String number = parent.number.isEmpty() ? String.valueOf(count) : parent.number + "." + count;

            // 优先用标题文本里的已有编号（与 SectionTreeBuilder.generateSectionNumber 一致）
            boolean textNum = false;
            String[] extracted = extractNumberPrefix(info.text.toString());
            if (extracted != null && !extracted[0].isEmpty()) {
                number = extracted[0];
                textNum = true;
            }

            // 记录祖先标题的 body 索引（不含 root，不含自身）
            List<Integer> anc = new ArrayList<>();
            for (StreamNode n : stack) {
                if (n != root) anc.add(n.startIndex);
            }

            StreamNode node = new StreamNode(level, number, bodyIndex, realHeading, info.text.toString());
            node.endIndex = -1;
            node.ancestorIndices = anc;
            node.textNum = textNum;
            node.childrenCount = 0;

            all.add(node);
            stack.push(node);
        }
        return all;
    }

    // ===================== 第 2 遍：抽取片段 XML =====================

    /**
     * 顺序流式读 document.xml，仅抽取各目标章节区间内的元素原始 XML。
     * 对每章：目标有文本编号时只需 [start,end) 子树（祖先编号由目标自身文本驱动，findByNumber 仍命中）；
     * 目标无文本编号（编号靠计数生成）时额外纳入其祖先标题行，以复现计数生成的编号。
     */
    private static Map<String, List<String>> captureFragments(InputStream docIs, Map<String, StreamNode> wanted,
                                                               Set<Integer> mislabeledBodyIndices,
                                                               Map<String, List<Integer>> capturedIndices)
            throws Exception {
        XMLInputFactory inF = XMLInputFactory.newFactory();
        XMLEventReader reader = inF.createXMLEventReader(docIs);
        XMLOutputFactory outF = XMLOutputFactory.newFactory();
        outF.setProperty(XMLOutputFactory.IS_REPAIRING_NAMESPACES, Boolean.TRUE);

        Map<String, List<String>> buffers = new LinkedHashMap<>();
        for (String n : wanted.keySet()) {
            buffers.put(n, new ArrayList<>());
            capturedIndices.put(n, new ArrayList<>());
        }

        boolean inBody = false;
        int bodyIndex = -1;

        while (reader.hasNext()) {
            XMLEvent ev = reader.nextEvent();
            if (!ev.isStartElement()) {
                if (ev.isEndElement() && "body".equals(localName(ev.asEndElement().getName()))) break;
                continue;
            }
            StartElement se = ev.asStartElement();
            String local = localName(se.getName());
            if (!inBody) {
                if ("body".equals(local)) inBody = true;
                continue;
            }
            if (!("p".equals(local) || "tbl".equals(local) || "sdt".equals(local))) {
                skipElement(reader); // 整体跳过 sectPr 等非内容元素
                continue;
            }
            bodyIndex++;

            boolean captured = false;
            for (Map.Entry<String, StreamNode> e : wanted.entrySet()) {
                StreamNode node = e.getValue();
                // 仅抽取目标章节自身子树 [start,end)（不含祖先/兄弟）。
                // 片段的 body 元素即等于该章节（标题+子孙），与整篇树上该节点 getAllElements 完全对应；
                // 编号由合并阶段 HeadingRenumberer 重新生成，无需在片段内复现计数编号。
                if (bodyIndex >= node.startIndex && bodyIndex < node.endIndex) {
                    String xml = captureElement(reader, outF, se);
                    // 合并前预检流式化：误标正文标题段落就地降级为 outlineLvl=9（正文文本），
                    // 使其不再被提升为顶层章节、从根源杜绝合并膨胀——等价于 DocxLinter.normalize。
                    // 关键例外：被定位章节【自身】的标题段落绝不能降级——它是用户显式选择要合并的
                    // 锚点章节，一旦被降级为 outlineLvl=9，整棵子树失去父章节而塌缩（其余子章节沦为
                    // 兄弟、甚至丢失），正是“同级合并只并入第一节、后续子章节丢失”的根因。
                    // 仅当该段落不是被定位章节自身的标题时才执行降级。
                    if (mislabeledBodyIndices != null && "p".equals(local)
                            && mislabeledBodyIndices.contains(bodyIndex)
                            && bodyIndex != node.startIndex) {
                        xml = injectOutlineLvl9(xml);
                    }
                    buffers.get(e.getKey()).add(xml);
                    capturedIndices.get(e.getKey()).add(bodyIndex);
                    captured = true;
                    break;
                }
            }
            if (!captured) {
                skipElement(reader); // 跳过（不捕获）
            }
        }
        return buffers;
    }

    /** 从 reader 当前 START 元素起，写出该元素（含子元素）到字符串 */
    private static String captureElement(XMLEventReader reader, XMLOutputFactory outF, StartElement start)
            throws Exception {
        StringWriter sw = new StringWriter();
        XMLEventWriter ew = outF.createXMLEventWriter(sw);
        int depth = 0;
        XMLEvent ev = start;
        do {
            ew.add(ev);
            if (ev.isStartElement()) depth++;
            else if (ev.isEndElement()) depth--;
            if (depth == 0) break;
            ev = reader.nextEvent();
        } while (true);
        ew.close();
        return sw.toString();
    }

    /** 跳过当前元素（起始事件已由调用方读取，故从深度 1 开始，消费其全部内部事件，不输出） */
    private static void skipElement(XMLEventReader reader) throws Exception {
        int depth = 1;
        XMLEvent ev;
        do {
            ev = reader.nextEvent();
            if (ev.isStartElement()) depth++;
            else if (ev.isEndElement()) depth--;
        } while (depth > 0);
    }

    // ===================== 轻量标题判定（对齐 HeadingDetector） =====================

    /**
     * 复刻 {@code HeadingDetector.detectHeadingLevel} 的核心优先级，但只基于 raw 字段
     * （outlineLvl / pStyle / text / toc 标记 / 样式名与 basedOn 链），不构造 XWPFParagraph。
     *
     * @return 标题层级 1-9；非标题返回 0
     */
    private static int detectLevel(ParaInfo info, StyleResolver resolver) {
        String text = info.text == null ? "" : info.text.toString().trim();
        if (text.isEmpty()) return 0;
        String pStyle = info.pStyle;
        if (pStyle != null) {
            String low = pStyle.toLowerCase();
            if (low.equals("normal") || low.equals("正文") || low.equals("body text") || low.equals("body")) return 0;
            if (low.contains("table of contents")) return 0;
        }
        // 策略2（优先于样式名）：大纲级别
        if (info.outlineLvl != null) {
            if (info.outlineLvl >= 9) return 0; // outlineLvl=9 表示"正文文本"
            return info.outlineLvl + 1;
        }
        // 排除真正的目录条目（必须在样式名判定之前）
        if (isTocEntry(text, pStyle, info.hasTocField)) return 0;
        // 策略1：真实 Word 标题样式（HeadingN / 标题N / tocN），含样式名与 basedOn 链（由 resolver 覆盖）
        if (pStyle != null) {
            Integer l = resolver.directHeadingLevel(pStyle);
            if (l != null) return l;
        }
        // 策略3：文本编号模式（正文长度限制，与 HeadingDetector.detectByTextPattern 一致）
        if (text.length() <= 120) {
            Matcher mn = NUMBERED_SECTION_PATTERN.matcher(text);
            if (mn.find()) {
                int l = mn.group(1).split("\\.").length;
                if (l >= 1 && l <= 9) return l;
            }
            if (CHINESE_CHAPTER_PATTERN.matcher(text).find()) return 1;
        }
        // 策略4：样式继承链（basedOn 指向 HeadingN）
        if (pStyle != null) {
            Integer l = resolver.inheritedHeadingLevel(pStyle);
            if (l != null) return l;
        }
        return 0;
    }

    /** 复刻 {@code HeadingDetector.isRealHeading}：outlineLvl<9 或解析为真实标题样式 */
    private static boolean isRealHeading(ParaInfo info, StyleResolver resolver) {
        if (info.outlineLvl != null && info.outlineLvl < 9) return true;
        if (info.pStyle != null && resolver.directHeadingLevel(info.pStyle) != null) return true;
        return false;
    }

    /** 复刻 {@code SourceHeadingNormalizer.isPseudoHeading} 的判定（基于 run 级格式化统计） */
    private static boolean isPseudoHeading(ParaInfo info, boolean realHeading) {
        String text = info.text == null ? "" : info.text.toString().trim();
        if (text.isEmpty() || text.length() > 120) return false;
        if (realHeading) return false;
        if (info.outlineLvl != null && info.outlineLvl >= 9) return true; // 已显式标记为"正文文本"
        int bold = info.boldRuns, large = info.largeFontRuns, total = info.totalRuns;
        if (bold > 0 && text.length() <= 60) return true;
        if (large > 0 && text.length() <= 60) return true;
        if (total > 0 && (bold + large) >= total * 0.5 && text.length() <= 80) return true;
        return false;
    }

    /** 复刻 {@code HeadingDetector.isTocEntry}（不含 XWPFParagraph，基于 text/pStyle/hasTocField） */
    private static boolean isTocEntry(String text, String pStyle, boolean hasTocField) {
        if (text == null || text.isEmpty()) return false;
        if (pStyle != null) {
            String low = pStyle.toLowerCase();
            if (low.startsWith("toc") || low.contains("table of contents")) return true;
        }
        if (hasTocField) return true;
        String trimmed = text.trim();
        if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+?\\.{3,}\\d+$")) return true;
        if (trimmed.matches("^\\d+[\\s\\t]+\\d+(?:\\.\\d+)*\\.\\s+.+$") && trimmed.length() <= 120) return true;
        if (trimmed.contains("\t")) {
            String[] parts = trimmed.split("\t");
            if (parts.length >= 2 && parts[parts.length - 1].trim().matches("\\d+")) return true;
        }
        if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+[\\s\\t]+\\d+$")) return true;
        if (trimmed.length() <= 60 && CHINESE_CHAPTER_PATTERN.matcher(trimmed).find()) {
            if (trimmed.matches("^.+[\\s\\t]+\\d+$") || trimmed.matches("^.+\\.{3,}\\d+$")) return true;
        }
        if (trimmed.replaceAll("\\s+", "").equals("目录") || trimmed.startsWith("目录\t")) return true;
        if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+\\d{1,4}$")
                || trimmed.matches("^第[一二三四五六七八九十百零]+章\\s+.+\\d{1,4}$")) return true;
        return false;
    }

    /**
     * 从标题文本提取前导数字编号，如 "3.1 服务端" -> ["3.1", "服务端"]。
     * 复刻 {@code HeadingDetector.extractNumberPrefix(text)}（无 expectedLevel，不截断）。
     */
    private static String[] extractNumberPrefix(String text) {
        if (text == null) return null;
        String trimmed = text.trim();
        trimmed = trimmed.replaceAll("(?<=\\d)\\s+(?=\\.)|(?<=\\.)\\s+(?=\\d)", "");
        Matcher matcher = NUMBER_PREFIX_PATTERN.matcher(trimmed);
        if (matcher.find()) {
            return new String[]{matcher.group(1), matcher.group(2).trim()};
        }
        Matcher loose = NUMBER_PREFIX_LOOSE_PATTERN.matcher(trimmed);
        if (loose.find()) {
            String rawNumber = loose.group(1).trim().replaceAll("\\s+", "");
            String title = loose.group(2).trim();
            if (!title.isEmpty()) {
                return new String[]{rawNumber, title};
            }
        }
        return null;
    }

    /** 复刻 {@code HeadingDetector.matchHeadingStyle}（HeadingN / 标题N / tocN） */
    private static Integer matchHeadingStyleRaw(String styleId) {
        if (styleId == null) return null;
        Matcher m = HEADING_STYLE_PATTERN.matcher(styleId);
        if (m.matches()) {
            int level = Integer.parseInt(m.group(1));
            if (level >= 1 && level <= 9) return level;
        }
        if (styleId.contains("标题")) {
            String digits = styleId.replaceAll("[^\\d]", "");
            if (!digits.isEmpty()) {
                int level = Integer.parseInt(digits);
                if (level >= 1 && level <= 9) return level;
            }
        }
        Matcher tocM = Pattern.compile("(?:toc|目录)\\s*(\\d)").matcher(styleId.toLowerCase());
        if (tocM.find()) {
            int level = Integer.parseInt(tocM.group(1));
            if (level >= 1 && level <= 9) return level;
        }
        return null;
    }

    /** 扫描一个 body 段落（w:p）的内部事件，提取判定所需的全部字段（含 run 级格式化统计） */
    private static ParaInfo scanParagraph(XMLEventReader reader, StartElement start) throws Exception {
        ParaInfo info = new ParaInfo();
        int depth = 0;
        XMLEvent ev = start;
        do {
            if (ev.isStartElement()) {
                depth++;
                StartElement se = ev.asStartElement();
                String ln = localName(se.getName());
                if ("outlineLvl".equals(ln) && info.outlineLvl == null) {
                    Attribute a = se.getAttributeByName(new QName(NS_W, "val"));
                    if (a != null) info.outlineLvl = Integer.parseInt(a.getValue());
                } else if ("pStyle".equals(ln) && info.pStyle == null) {
                    Attribute a = se.getAttributeByName(new QName(NS_W, "val"));
                    if (a != null) {
                        info.pStyle = a.getValue();
                        if (info.pStyle.toLowerCase().startsWith("toc")) info.tocStyle = true;
                    }
                } else if ("r".equals(ln)) {
                    info.totalRuns++;
                } else if (("b".equals(ln) || "bCs".equals(ln))) {
                    Attribute a = se.getAttributeByName(new QName(NS_W, "val"));
                    boolean off = a != null && ("0".equals(a.getValue()) || "false".equalsIgnoreCase(a.getValue())
                            || "off".equalsIgnoreCase(a.getValue()));
                    if (!off) info.boldRuns++;
                } else if (("sz".equals(ln) || "szCs".equals(ln))) {
                    Attribute a = se.getAttributeByName(new QName(NS_W, "val"));
                    if (a != null) {
                        try {
                            int sz = Integer.parseInt(a.getValue());
                            if (sz > info.maxSz) info.maxSz = sz;
                        } catch (Exception ignore) {}
                    }
                } else if ("t".equals(ln)) {
                    XMLEvent next = reader.peek();
                    if (next.isCharacters()) info.text.append(next.asCharacters().getData());
                } else if ("tab".equals(ln)) {
                    info.text.append("\t");
                } else if ("br".equals(ln) || "cr".equals(ln)) {
                    info.text.append("\n");
                } else if ("instrText".equals(ln)) {
                    XMLEvent next = reader.peek();
                    if (next.isCharacters()) {
                        String v = next.asCharacters().getData().toLowerCase();
                        if (v.contains("toc") || v.contains("pageref") || v.contains("_toc")) info.hasTocField = true;
                    }
                }
            } else if (ev.isEndElement()) {
                depth--;
            }
            if (depth == 0) break;
            ev = reader.nextEvent();
        } while (true);
        info.largeFontRuns = info.maxSz > 26 ? 1 : 0; // >13pt 视为大字号
        return info;
    }

    // ===================== 构建极简文档 =====================

    /**
     * 构建极简 docx：直接按条目重建 OOXML ZIP 容器——
     * 复用源文档<b>已验证有效</b>的容器骨架（[Content_Types].xml、_rels/.rels、
     * word/_rels/document.xml.rels），仅把 word/document.xml 换成只含片段 body 的版本，
     * 并复制样式/编号/脚注/尾注/批注等小部件与片段实际引用的内部关系（图片/内部超链接）。
     *
     * <p>不依赖 {@code OPCPackage.create()} 从零搭建（那样会丢失包级 officeDocument 关系，
     * 重开时报 "no core document found"）。写好字节流后以 {@code OPCPackage.open(字节流)}
     * 重新打开为标准 XWPFDocument。</p>
     */
    private static XWPFDocument buildMinimalDoc(Path sourceFile, OPCPackage sourcePkg, PackagePart sourceDocPart,
                                                List<String> fragmentXml, Set<String> rIds) throws Exception {
        Map<String, byte[]> entries = new LinkedHashMap<>();

        // [Content_Types].xml 必须作为 ZIP 首条目；优先复用源的（已声明全部媒体扩展名），否则用最小默认。
        try (ZipFile zf = new ZipFile(sourceFile.toFile())) {
            byte[] ct = readZipEntry(zf, "[Content_Types].xml");
            entries.put("[Content_Types].xml", ct != null ? ct : defaultContentTypes());

            // 包级与文档级关系骨架（含 officeDocument、styles/numbering 等关系，均来自源，结构有效）
            putEntry(entries, "_rels/.rels", readZipEntry(zf, "_rels/.rels"));
            putEntry(entries, "docProps/core.xml", readZipEntry(zf, "docProps/core.xml"));
            putEntry(entries, "docProps/app.xml", readZipEntry(zf, "docProps/app.xml"));
            putEntry(entries, "docProps/custom.xml", readZipEntry(zf, "docProps/custom.xml"));

            // 文档级小部件（保持源内容，使 StyleNumberingTransfer 等可工作）
            putEntry(entries, "word/styles.xml", readZipEntry(zf, "word/styles.xml"));
            putEntry(entries, "word/numbering.xml", readZipEntry(zf, "word/numbering.xml"));
            putEntry(entries, "word/footnotes.xml", readZipEntry(zf, "word/footnotes.xml"));
            putEntry(entries, "word/endnotes.xml", readZipEntry(zf, "word/endnotes.xml"));
            putEntry(entries, "word/comments.xml", readZipEntry(zf, "word/comments.xml"));
            // 文档关系骨架先读出，待装配完 entries 后裁剪掉「指向未打包部件」的悬空关系（见下方 pruneDocumentRels），
            // 消除 POI 打开极简包时 "Skipped invalid entry /word/header1.xml" 等良性却误导的告警。
            byte[] docRels = readZipEntry(zf, "word/_rels/document.xml.rels");

            // 仅复制片段实际引用的<b>内部</b>关系目标（图片、内部超链接…），保持原 rId 与部件名，使关系直接命中
            PackageRelationshipCollection rels = sourceDocPart.getRelationships();
            for (PackageRelationship rel : rels) {
                if (!rIds.contains(rel.getId())) continue;
                if (rel.getTargetMode() == TargetMode.EXTERNAL) continue;
                try {
                    PackagePart related = sourceDocPart.getRelatedPart(rel);
                    if (related == null) continue;
                    String name = related.getPartName().getName();
                    if (name.startsWith("/")) name = name.substring(1);
                    if (!entries.containsKey(name)) {
                        byte[] b = readZipEntry(zf, name);
                        if (b != null) entries.put(name, b);
                    }
                } catch (Exception e) {
                    LOG.debug("[流式] 复制关系部件 {} 失败（非致命）: {}", rel.getId(), e.getMessage());
                }
            }

            // 裁剪 document.xml.rels：仅保留指向已打包部件的（内部）关系，丢弃指向 header/footer/theme/
            // fontTable/settings 等极简片段未复制部件的悬空关系——这些部件由 HeaderFooterTransfer
            // （基于原始源 OPC 包）在合并阶段转入目标，并非丢失；保留悬空关系只会在打开极简包时产生误导告警。
            if (docRels != null) {
                entries.put("word/_rels/document.xml.rels", pruneDocumentRels(docRels, entries.keySet()));
            }
        }

        // 仅含片段 body 的新 document.xml（声明常用命名空间，确保 r: 等属性可解析）
        StringBuilder body = new StringBuilder();
        for (String xml : fragmentXml) body.append(xml);
        String docXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<w:document xmlns:w=\"" + NS_W + "\" "
                + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
                + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
                + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
                + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
                + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" "
                + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" "
                + "xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" "
                + "xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" "
                + "xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\">"
                + "<w:body>" + body + "</w:body></w:document>";
        entries.put("word/document.xml", docXml.getBytes(StandardCharsets.UTF_8));

        // 写出 ZIP（[Content_Types].xml 已保证为首条目）
        Path tmp = Files.createTempFile("stream-src-", ".docx");
        try (OutputStream fos = Files.newOutputStream(tmp);
             ZipOutputStream zos = new ZipOutputStream(fos)) {
            for (Map.Entry<String, byte[]> e : entries.entrySet()) {
                if (e.getValue() == null) continue; // 源里没有的可选部件（如 comments.xml）跳过
                ZipEntry ze = new ZipEntry(e.getKey());
                zos.putNextEntry(ze);
                zos.write(e.getValue());
                zos.closeEntry();
            }
        }
        byte[] bytes = Files.readAllBytes(tmp);
        try { Files.deleteIfExists(tmp); } catch (Exception ignore) {}

        OPCPackage reopen = OPCPackage.open(new ByteArrayInputStream(bytes));
        return new XWPFDocument(reopen);
    }

    private static void putEntry(Map<String, byte[]> entries, String name, byte[] data) {
        if (data != null && !entries.containsKey(name)) entries.put(name, data);
    }

    /**
     * 裁剪 document.xml.rels：丢弃指向「极简片段未打包部件」的悬空内部关系（header/footer/theme/
     * fontTable/settings 等）。这些部件由 {@code HeaderFooterTransfer}（基于原始源 OPC 包）在合并
     * 阶段转入目标文档，并非丢失；保留悬空关系只会在 POI 打开极简包时打印
     * "Skipped invalid entry /word/header1.xml" 这类良性却误导的告警。外部关系（如网页超链接）一律保留。
     *
     * @param relsBytes 源 document.xml.rels 原始字节
     * @param packedPartNames 极简 docx 已打包的部件名集合（如 "word/styles.xml"）
     * @return 裁剪后的 rels 字节
     */
    private static byte[] pruneDocumentRels(byte[] relsBytes, Set<String> packedPartNames) {
        String xml = new String(relsBytes, StandardCharsets.UTF_8);
        Pattern relP = Pattern.compile("<Relationship\\b[^>]*?/>", Pattern.DOTALL);
        Matcher m = relP.matcher(xml);
        StringBuilder sb = new StringBuilder();
        int last = 0;
        while (m.find()) {
            sb.append(xml, last, m.start());
            String rel = m.group();
            if (keepRel(rel, packedPartNames)) sb.append(rel);
            last = m.end();
        }
        sb.append(xml, last, xml.length());
        return sb.toString().getBytes(StandardCharsets.UTF_8);
    }

    private static boolean keepRel(String rel, Set<String> packedPartNames) {
        // 外部关系（如网页超链接）不指向包内部件，保留
        if (rel.contains("TargetMode=\"External\"")) return true;
        String target = extractAttr(rel, "Target");
        if (target == null) return true; // 解析不出则保守保留
        String resolved = target.startsWith("./") ? target.substring(2) : target;
        return packedPartNames.contains("word/" + resolved);
    }

    private static String extractAttr(String el, String name) {
        Matcher m = Pattern.compile(name + "=\"([^\"]*)\"").matcher(el);
        return m.find() ? m.group(1) : null;
    }

    private static byte[] readZipEntry(ZipFile zf, String name) throws IOException {
        ZipEntry ze = zf.getEntry(name);
        if (ze == null) return null;
        try (InputStream is = zf.getInputStream(ze)) {
            ByteArrayOutputStream bos = new ByteArrayOutputStream();
            is.transferTo(bos);
            return bos.toByteArray();
        }
    }

    /** 源 [Content_Types].xml 不可用时的最小兜底（覆盖常见媒体扩展名与文档级部件） */
    private static byte[] defaultContentTypes() {
        return ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Default Extension=\"png\" ContentType=\"image/png\"/>"
                + "<Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>"
                + "<Default Extension=\"jpg\" ContentType=\"image/jpeg\"/>"
                + "<Default Extension=\"gif\" ContentType=\"image/gif\"/>"
                + "<Default Extension=\"bmp\" ContentType=\"image/bmp\"/>"
                + "<Default Extension=\"emf\" ContentType=\"image/x-emf\"/>"
                + "<Default Extension=\"wmf\" ContentType=\"image/x-wmf\"/>"
                + "<Default Extension=\"tiff\" ContentType=\"image/tiff\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
                + "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>"
                + "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/>"
                + "<Override PartName=\"/word/endnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml\"/>"
                + "<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/>"
                + "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>"
                + "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>"
                + "</Types>").getBytes(StandardCharsets.UTF_8);
    }

    private static String localName(QName q) {
        return q == null ? "" : q.getLocalPart();
    }

    // ===================== 合并前预检（lint）流式化 =====================

    /**
     * 合并前预检（流式版）：单次 StAX 扫描整篇 document.xml，复刻 {@link com.docxmerger.lint.DocxLinter}
     * 的检测逻辑，找出"浅声明 + 深嵌套 + 文本像正文"的误标正文标题段落，返回其 body 序号集合。
     * 与 DocxLinter 等价，但<b>不构建 XWPF DOM</b>（峰值堆 O(1)，与文档大小脱钩）。
     *
     * @return 预检结果（误标段落的 body 序号、示例文本、信息性发现数）
     */
    public static LintResult lintSource(Path sourceFile) throws StreamingExtractException {
        OPCPackage pkg = null;
        try {
            pkg = OPCPackage.open(sourceFile.toFile());
            PackagePart docPart = pkg.getPartsByContentType(CT_DOCUMENT).iterator().next();
            StyleResolver resolver = StyleResolver.build(pkg);
            try (InputStream is = docPart.getInputStream()) {
                return lintScan(is, resolver);
            }
        } catch (StreamingExtractException e) {
            throw e;
        } catch (Exception e) {
            throw new StreamingExtractException("流式 lint 失败: " + e.getMessage(), e);
        } finally {
            if (pkg != null) {
                try { pkg.close(); } catch (Exception ignore) {}
            }
        }
    }

    /** 单次扫描：复刻 DocxLinter.lint 的两遍逻辑（合并为一遍） */
    private static LintResult lintScan(InputStream docIs, StyleResolver resolver) throws Exception {
        XMLInputFactory inF = XMLInputFactory.newFactory();
        inF.setProperty(XMLInputFactory.IS_COALESCING, false);
        XMLEventReader reader = inF.createXMLEventReader(docIs);

        // 栈：维护当前章节层级上下文（每元素 = 声明层级），stack.size() 即"当前所处章节树深度"。
        // 与 DocxLinter 一致：包含"所有被 detectHeadingLevel 识别为标题"的段落（含伪标题/列表项）。
        ArrayDeque<Integer> stack = new ArrayDeque<>();
        Set<Integer> mislabeled = new LinkedHashSet<>();
        List<String> samples = new ArrayList<>();
        int infoCount = 0;

        boolean inBody = false;
        int bodyIndex = -1;
        while (reader.hasNext()) {
            XMLEvent ev = reader.nextEvent();
            if (!ev.isStartElement()) {
                if (ev.isEndElement() && "body".equals(localName(ev.asEndElement().getName()))) break;
                continue;
            }
            StartElement se = ev.asStartElement();
            String local = localName(se.getName());
            if (!inBody) {
                if ("body".equals(local)) inBody = true;
                continue;
            }
            if (!("p".equals(local) || "tbl".equals(local) || "sdt".equals(local))) {
                skipElement(reader); // 整体跳过 sectPr 等非内容元素
                continue;
            }
            bodyIndex++;
            if (!"p".equals(local)) {
                skipElement(reader); // 表格/SDT 作为单一 body 元素，整体跳过其内部
                continue;
            }

            ParaInfo info = scanParagraph(reader, se);
            int lvl = lintDetectLevel(info, resolver);
            if (lvl > 0) {
                // 弹栈前的栈深度 = 该段落"出现时"所处的章节树深度（误标 L1 会因此显示很深）
                int nestingDepth = stack.size() + 1;
                // 弹栈：清除所有层级 ≥ 当前层级的祖先，定位到正确的父章节
                while (!stack.isEmpty() && stack.peek() >= lvl) {
                    stack.pop();
                }
                String text = info.text.toString().trim();
                // 误标正文标题：浅声明 + 深嵌套 + 文本像正文说明/小节标签
                if (lvl <= LINT_SHALLOW_DECL_LEVEL && nestingDepth >= LINT_DEEP_NEST_THRESHOLD
                        && (looksLikeBodyNote(text) || hasBodyLabelKeyword(text))) {
                    mislabeled.add(bodyIndex);
                    if (samples.size() < 10) samples.add(text);
                }
                stack.push(lvl);
            }
            // 信息性发现：真实标题样式但缺 outlineLvl（不阻断合并，仅提示）
            if (hasHeadingStyleButNoOutline(info, resolver) && info.outlineLvl == null) {
                infoCount++;
            }
        }
        return new LintResult(mislabeled, samples, infoCount);
    }

    /**
     * 复刻 {@code HeadingDetector.detectHeadingLevel} 的层级判定（用于 lint 检测），
     * 与 {@link #detectLevel} 的唯一差异是样式继承链只取"单层 basedOn"（与 HeadingDetector
     * 的 {@code detectByStyleInheritance} 一致），以保证流式 lint 与 DocxLinter 完全等价。
     */
    private static int lintDetectLevel(ParaInfo info, StyleResolver resolver) {
        String text = info.text == null ? "" : info.text.toString().trim();
        if (text.isEmpty()) return 0;
        String pStyle = info.pStyle;
        if (pStyle != null) {
            String low = pStyle.toLowerCase();
            if (low.equals("normal") || low.equals("正文") || low.equals("body text") || low.equals("body")) return 0;
            if (low.contains("table of contents")) return 0;
        }
        // 策略2（优先于样式名）：大纲级别
        if (info.outlineLvl != null) {
            if (info.outlineLvl >= 9) return 0; // outlineLvl=9 表示"正文文本"
            return info.outlineLvl + 1;
        }
        // 排除真正的目录条目（必须在样式名判定之前）
        if (isTocEntry(text, pStyle, info.hasTocField)) return 0;
        // 策略1：真实 Word 标题样式（HeadingN / 标题N / tocN），含样式名与 basedOn 链（由 resolver 覆盖）
        if (pStyle != null) {
            Integer l = resolver.directHeadingLevel(pStyle);
            if (l != null) return l;
        }
        // 策略3：文本编号模式（正文长度限制，与 HeadingDetector.detectByTextPattern 一致）
        if (text.length() <= 120) {
            Matcher mn = NUMBERED_SECTION_PATTERN.matcher(text);
            if (mn.find()) {
                int l = mn.group(1).split("\\.").length;
                if (l >= 1 && l <= 9) return l;
            }
            if (CHINESE_CHAPTER_PATTERN.matcher(text).find()) return 1;
        }
        // 策略4：样式继承链（仅单层 basedOn，与 HeadingDetector.detectByStyleInheritance 一致）
        if (pStyle != null) {
            String basedOn = resolver.basedOnOf.get(pStyle);
            if (basedOn != null) {
                Integer l = resolver.directHeadingLevel(basedOn);
                if (l != null) return l;
            }
        }
        return 0;
    }

    /** 复刻 {@code DocxLinter.looksLikeBodyNote}：文本含约束性措辞/句中标点，或明显偏长 */
    private static boolean looksLikeBodyNote(String text) {
        if (text == null || text.isEmpty()) return false;
        String t = text.trim();
        if (LINT_BODY_NOTE_HINT.matcher(t).find()) return true;
        return t.length() > LINT_LONG_TEXT_THRESHOLD;
    }

    /** 复刻 {@code DocxLinter.hasBodyLabelKeyword}：文本含小节标签关键词 */
    private static boolean hasBodyLabelKeyword(String text) {
        if (text == null || text.isEmpty()) return false;
        String t = text.trim();
        for (String kw : LINT_SUBLABEL_KEYWORDS) {
            if (t.contains(kw)) return true;
        }
        return false;
    }

    /** 复刻 {@code DocxLinter.hasHeadingStyleButNoOutline}：真实标题样式但缺少 outlineLvl */
    private static boolean hasHeadingStyleButNoOutline(ParaInfo info, StyleResolver resolver) {
        String styleId = info.pStyle;
        if (styleId == null || styleId.isEmpty()) return false;
        Integer direct = matchHeadingStyleRaw(styleId);
        if (direct == null) {
            String name = resolver.nameOf.get(styleId);
            if (name == null || matchHeadingStyleRaw(name) == null) return false;
        }
        return info.outlineLvl == null;
    }

    /**
     * 把捕获到的 {@code <w:p>} 段落 XML 就地降级为"正文文本"：确保其 {@code <w:pPr>} 内含
     * {@code <w:outlineLvl w:val="9"/>}（已有则把 val 改写为 9，缺则补，无 pPr 则新增）。
     * 等价于点 {@code DocxLinter.normalize} 对同一段落写入 outlineLvl=9。
     */
    private static String injectOutlineLvl9(String pXml) throws Exception {
        XMLInputFactory inF = XMLInputFactory.newFactory();
        XMLEventReader r = inF.createXMLEventReader(new StringReader(pXml));
        XMLOutputFactory outF = XMLOutputFactory.newFactory();
        outF.setProperty(XMLOutputFactory.IS_REPAIRING_NAMESPACES, Boolean.TRUE);
        StringWriter sw = new StringWriter();
        XMLEventWriter w = outF.createXMLEventWriter(sw);
        XMLEventFactory ef = XMLEventFactory.newFactory();

        boolean rootWritten = false;
        boolean pPrDone = false;        // 是否已确保 pPr(+outlineLvl) 存在
        boolean inPPr = false;
        boolean outlineInPPr = false;   // 当前 pPr 内是否已写/见到 outlineLvl
        String skipEndLocal = null;     // 跳过下一个该 local 的结束事件（override outlineLvl 时）

        while (r.hasNext()) {
            XMLEvent ev = r.nextEvent();
            if (skipEndLocal != null) {
                if (ev.isEndElement() && localName(ev.asEndElement().getName()).equals(skipEndLocal)) {
                    skipEndLocal = null;
                    continue;
                }
            }
            if (ev.isStartElement()) {
                StartElement se = ev.asStartElement();
                String ln = localName(se.getName());
                if (!rootWritten) {
                    w.add(ev); rootWritten = true; continue;
                }
                if ("pPr".equals(ln)) {
                    w.add(ev); inPPr = true; outlineInPPr = false; pPrDone = true; continue;
                }
                // 首个子元素到达：若尚无 pPr，先插入 <w:pPr><w:outlineLvl w:val="9"/></w:pPr>
                if (!pPrDone) {
                    w.add(ef.createStartElement("w", NS_W, "pPr"));
                    w.add(ef.createStartElement("w", NS_W, "outlineLvl"));
                    w.add(ef.createAttribute("w", NS_W, "val", "9"));
                    w.add(ef.createEndElement("w", NS_W, "outlineLvl"));
                    w.add(ef.createEndElement("w", NS_W, "pPr"));
                    pPrDone = true;
                }
                if (inPPr && "outlineLvl".equals(ln)) {
                    // 覆盖已有 outlineLvl：改写为 val=9（跳过原始的起止事件）
                    w.add(ef.createStartElement("w", NS_W, "outlineLvl"));
                    w.add(ef.createAttribute("w", NS_W, "val", "9"));
                    w.add(ef.createEndElement("w", NS_W, "outlineLvl"));
                    outlineInPPr = true;
                    skipEndLocal = "outlineLvl";
                    continue;
                }
                w.add(ev);
            } else if (ev.isEndElement()) {
                EndElement ee = ev.asEndElement();
                String ln = localName(ee.getName());
                if ("pPr".equals(ln)) {
                    if (inPPr && !outlineInPPr) {
                        w.add(ef.createStartElement("w", NS_W, "outlineLvl"));
                        w.add(ef.createAttribute("w", NS_W, "val", "9"));
                        w.add(ef.createEndElement("w", NS_W, "outlineLvl"));
                    }
                    inPPr = false;
                }
                w.add(ev);
            } else {
                // 文本/空白：若 pPr 尚未插入（root 与首个元素/文本之间），先插入
                if (!pPrDone && rootWritten) {
                    w.add(ef.createStartElement("w", NS_W, "pPr"));
                    w.add(ef.createStartElement("w", NS_W, "outlineLvl"));
                    w.add(ef.createAttribute("w", NS_W, "val", "9"));
                    w.add(ef.createEndElement("w", NS_W, "outlineLvl"));
                    w.add(ef.createEndElement("w", NS_W, "pPr"));
                    pPrDone = true;
                }
                w.add(ev);
            }
        }
        w.close();
        String result = sw.toString();
        // StAX repairing writer 会在片段根部前置一个 XML 声明（<?xml ...?>），
        // 若直接拼进 word/document.xml 中部会触发 "不允许有匹配 [xX][mM][lL] 的处理指令目标"
        // 解析错误，故在此剔除（xmlns:w 等命名空间声明仍在根 <w:p> 起始标签上，不受影响）。
        if (result.startsWith("<?xml") || result.startsWith("<?XML")) {
            int end = result.indexOf("?>");
            if (end >= 0) {
                result = result.substring(end + 2);
                int firstLt = result.indexOf('<');
                if (firstLt > 0) result = result.substring(firstLt);
            }
        }
        return result;
    }

    /** 流式预检结果 */
    public static final class LintResult {
        /** 被判定为"误标正文标题"的段落 body 序号（供 captureFragments 就地降级 outlineLvl=9） */
        public final Set<Integer> mislabeledBodyIndices;
        /** 误标段落的文本样本（前若干条，用于日志/诊断） */
        public final List<String> mislabeledSamples;
        /** 信息性发现数（真实标题样式但缺 outlineLvl） */
        public final int infoCount;

        public LintResult(Set<Integer> mislabeledBodyIndices, List<String> mislabeledSamples, int infoCount) {
            this.mislabeledBodyIndices = mislabeledBodyIndices;
            this.mislabeledSamples = mislabeledSamples;
            this.infoCount = infoCount;
        }
    }

    // ===================== 内部结构 =====================

    /** 定位/抽取阶段的章节节点（轻量，不构造 XWPF 对象） */
    private static final class StreamNode {
        final int level;
        final String number;
        final int startIndex;     // 该标题的 body 元素序号
        final boolean realHeading;
        final String text;        // 标题文本（用于诊断比对）
        int endIndex = -1;        // 区间结束（独占），定位阶段填充
        List<Integer> ancestorIndices = Collections.emptyList();
        boolean textNum = false;  // 编号是否来自文本前缀（否则靠计数生成）
        int childrenCount = 0;

        StreamNode(int level, String number, int startIndex, boolean realHeading, String text) {
            this.level = level;
            this.number = number;
            this.startIndex = startIndex;
            this.realHeading = realHeading;
            this.text = text;
        }
    }

    /** 段落扫描结果 */
    private static final class ParaInfo {
        Integer outlineLvl = null;
        String pStyle = null;
        StringBuilder text = new StringBuilder();
        boolean tocStyle = false;
        boolean hasTocField = false;
        int boldRuns = 0;
        int largeFontRuns = 0;
        int totalRuns = 0;
        int maxSz = 0;
    }

    /**
     * 轻量样式解析器：从 word/styles.xml 构建 styleId -> {name, basedOn} 映射，
     * 使标题判定能解析"样式名"与"basedOn 继承链"（与 HeadingDetector 对齐）。
     */
    private static final class StyleResolver {
        private final Map<String, String> nameOf = new HashMap<>();
        private final Map<String, String> basedOnOf = new HashMap<>();

        static StyleResolver build(OPCPackage pkg) throws Exception {
            StyleResolver r = new StyleResolver();
            List<PackagePart> parts = new ArrayList<>(pkg.getPartsByName(Pattern.compile(".*/word/styles\\.xml")));
            if (parts.isEmpty()) return r;
            PackagePart styles = parts.get(0);
            XMLInputFactory inF = XMLInputFactory.newFactory();
            try (InputStream is = styles.getInputStream()) {
                XMLEventReader reader = inF.createXMLEventReader(is);
                String curId = null;
                while (reader.hasNext()) {
                    XMLEvent ev = reader.nextEvent();
                    if (ev.isStartElement()) {
                        StartElement se = ev.asStartElement();
                        String ln = localName(se.getName());
                        if ("style".equals(ln)) {
                            Attribute idA = se.getAttributeByName(new QName(NS_W, "styleId"));
                            curId = idA != null ? idA.getValue() : null;
                        } else if (curId != null && "name".equals(ln)) {
                            Attribute v = se.getAttributeByName(new QName(NS_W, "val"));
                            if (v != null) r.nameOf.put(curId, v.getValue());
                        } else if (curId != null && "basedOn".equals(ln)) {
                            Attribute v = se.getAttributeByName(new QName(NS_W, "val"));
                            if (v != null) r.basedOnOf.put(curId, v.getValue());
                        }
                    } else if (ev.isEndElement() && "style".equals(localName(ev.asEndElement().getName()))) {
                        curId = null;
                    }
                }
            }
            return r;
        }

        /** 直接标题层级：styleId 本身或样式名解析为 HeadingN/tocN/标题N（不含 basedOn 链） */
        Integer directHeadingLevel(String styleId) {
            if (styleId == null) return null;
            Integer l = matchHeadingStyleRaw(styleId);
            if (l != null) return l;
            String name = nameOf.get(styleId);
            if (name != null) {
                l = matchHeadingStyleRaw(name);
                if (l != null) return l;
            }
            return null;
        }

        /** 继承链标题层级：沿 basedOn 链解析为 HeadingN/tocN/标题N */
        Integer inheritedHeadingLevel(String styleId) {
            Set<String> seen = new HashSet<>();
            String cur = styleId;
            while (cur != null && seen.add(cur)) {
                Integer l = matchHeadingStyleRaw(cur);
                if (l != null) return l;
                String name = nameOf.get(cur);
                if (name != null) {
                    l = matchHeadingStyleRaw(name);
                    if (l != null) return l;
                }
                cur = basedOnOf.get(cur);
            }
            return null;
        }
    }

    // ===================== 整篇规范化（normalize）流式化 =====================

    /**
     * 整篇规范化（流式等价）：单次公共入口。打开源文档 OPC 包，基于流式 TOC 解析 + 全局顺序匹配，
     * 仅对 {@code wantedBodyIndices}（被合并章节的 body 序号并集）内的正文标题段落计算 apply 映射，
     * 不构建 XWPF DOM（峰值堆 O(1)）。
     *
     * @param wantedBodyIndices 被合并章节覆盖的顶层 body 元素序号集合
     * @return body 序号 -> 待套用的标题规范化项（number/title/level）
     */
    public static Map<Integer, NormalizeApply> scanNormalize(Path sourceFile, Set<Integer> wantedBodyIndices)
            throws StreamingExtractException {
        OPCPackage pkg = null;
        try {
            pkg = OPCPackage.open(sourceFile.toFile());
            PackagePart docPart = pkg.getPartsByContentType(CT_DOCUMENT).iterator().next();
            StyleResolver resolver = StyleResolver.build(pkg);
            return scanNormalizeInStream(docPart, wantedBodyIndices, resolver);
        } catch (StreamingExtractException e) {
            throw e;
        } catch (Exception e) {
            throw new StreamingExtractException("流式 normalize 失败: " + e.getMessage(), e);
        } finally {
            if (pkg != null) {
                try { pkg.close(); } catch (Exception ignore) {}
            }
        }
    }

    /**
     * 流式规范化核心：两遍扫描 document.xml（每次从 PackagePart 重新打开输入流，O(1) 内存）。
     * <ul>
     *   <li>第 1 遍：解析所有 TOC 条目，建立 {@code 归一化标题 -> 有序编号/层级列表} 映射；</li>
     *   <li>第 2 遍：全篇顺序匹配正文段落，维护"全局 cursor"推进（即使某段落不在 wanted 内也推进），
     *        仅当段落的 body 序号 ∈ wantedBodyIndices 时记录 apply——保证与被合并章节逐段一致。</li>
     * </ul>
     */
    private static Map<Integer, NormalizeApply> scanNormalizeInStream(PackagePart docPart,
                                                                      Set<Integer> wantedBodyIndices,
                                                                      StyleResolver resolver)
            throws Exception {
        // ---- 第 1 遍：TOC 大纲 ----
        List<NormalizeApply> toc = new ArrayList<>();
        Set<Integer> tocIndices = new HashSet<>();
        XMLInputFactory inFA = XMLInputFactory.newFactory();
        try (InputStream is = docPart.getInputStream()) {
            XMLEventReader reader = inFA.createXMLEventReader(is);
            boolean inBody = false;
            int bodyIndex = -1;
            while (reader.hasNext()) {
                XMLEvent ev = reader.nextEvent();
                if (!ev.isStartElement()) {
                    if (ev.isEndElement() && "body".equals(localName(ev.asEndElement().getName()))) break;
                    continue;
                }
                StartElement se = ev.asStartElement();
                String local = localName(se.getName());
                if (!inBody) {
                    if ("body".equals(local)) inBody = true;
                    continue;
                }
                if (!("p".equals(local) || "tbl".equals(local) || "sdt".equals(local))) {
                    skipElement(reader);
                    continue;
                }
                bodyIndex++;
                if (!"p".equals(local)) {
                    skipElement(reader);
                    continue;
                }
                ParaInfo info = scanParagraph(reader, se);
                NormalizeApply it = streamingParseTocEntry(info.text.toString());
                if (it != null) {
                    toc.add(it);
                    tocIndices.add(bodyIndex);
                }
            }
        }

        Map<String, List<NormalizeApply>> byTitle = new LinkedHashMap<>();
        for (NormalizeApply it : toc) {
            byTitle.computeIfAbsent(it.normTitle, k -> new ArrayList<>()).add(it);
        }
        Map<String, Integer> cursor = new HashMap<>();

        // ---- 第 2 遍：顺序匹配（全局 cursor） ----
        Map<Integer, NormalizeApply> applyMap = new LinkedHashMap<>();
        XMLInputFactory inFB = XMLInputFactory.newFactory();
        try (InputStream is = docPart.getInputStream()) {
            XMLEventReader reader = inFB.createXMLEventReader(is);
            boolean inBody = false;
            int bodyIndex = -1;
            while (reader.hasNext()) {
                XMLEvent ev = reader.nextEvent();
                if (!ev.isStartElement()) {
                    if (ev.isEndElement() && "body".equals(localName(ev.asEndElement().getName()))) break;
                    continue;
                }
                StartElement se = ev.asStartElement();
                String local = localName(se.getName());
                if (!inBody) {
                    if ("body".equals(local)) inBody = true;
                    continue;
                }
                if (!("p".equals(local) || "tbl".equals(local) || "sdt".equals(local))) {
                    skipElement(reader);
                    continue;
                }
                bodyIndex++;
                if (!"p".equals(local)) {
                    skipElement(reader);
                    continue;
                }
                ParaInfo info = scanParagraph(reader, se);
                // 跳过 TOC 条目（来自第 1 遍识别或文本本身可解析为 TOC）
                if (tocIndices.contains(bodyIndex)) continue;
                if (isRealHeading(info, resolver)) continue;   // 已是真实标题，保留原结构
                String t = info.text.toString().trim();
                if (t.isEmpty()) continue;
                if (streamingParseTocEntry(t) != null) continue;
                String norm = normalizeTitle(stripLeading(t));
                List<NormalizeApply> cands = byTitle.get(norm);
                if (cands != null) {
                    int idx = cursor.getOrDefault(norm, 0);
                    if (idx < cands.size()) {
                        NormalizeApply it = cands.get(idx);
                        cursor.put(norm, idx + 1);
                        if (wantedBodyIndices.contains(bodyIndex)) {
                            applyMap.put(bodyIndex, it);
                        }
                    }
                }
            }
        }
        return applyMap;
    }

    /** 解析一行文本是否为 TOC 条目，返回 NormalizeApply（含规范编号/标题/层级/归一化标题） */
    private static NormalizeApply streamingParseTocEntry(String text) {
        if (text == null) return null;
        String t = text.trim();
        if (t.length() > NORM_TOC_MAX_LENGTH) return null;
        Matcher m = NORM_TOC_NUMERIC.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        m = NORM_TOC_NUMERIC_SPACE.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        m = NORM_TOC_NUMERIC_DOTS.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        m = NORM_TOC_NUMERIC_PAGE_FIRST.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        m = NORM_TOC_NUMERIC_ATTACHED.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        m = NORM_TOC_NUMERIC_PLAIN.matcher(t);
        if (m.find()) return buildTocItem(m.group(1), m.group(2).trim());
        Matcher c = NORM_TOC_CHINESE.matcher(t);
        if (c.find()) {
            NormalizeApply it = new NormalizeApply();
            it.number = String.valueOf(chineseToArabic(c.group(1)));
            it.title = c.group(2).trim();
            it.level = 1;
            it.normTitle = normalizeTitle(it.title);
            return it;
        }
        return null;
    }

    private static NormalizeApply buildTocItem(String number, String title) {
        NormalizeApply it = new NormalizeApply();
        it.number = number;
        it.title = title;
        it.level = number.split("\\.").length;
        it.normTitle = normalizeTitle(title);
        return it.level >= 1 && it.level <= 9 ? it : null;
    }

    /** 去掉正文里自带的前导编号/中文章，只留标题（复用 DocxNormalizer.stripLeading 语义） */
    private static String stripLeading(String text) {
        String t = text.trim();
        Matcher n = NORM_LEADING_NUM.matcher(t);
        if (n.find()) t = t.substring(n.end());
        Matcher c = NORM_LEADING_CHINESE.matcher(t);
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
        if (cn.startsWith("十")) return 10 + map.getOrDefault(cn.substring(1), 0);
        if (cn.endsWith("十")) return map.getOrDefault(cn.substring(0, 1), 1) * 10;
        return map.getOrDefault(cn.substring(0, 1), 1) * 10 + map.getOrDefault(cn.substring(1), 0);
    }

    /** 流式规范化待套用项：被合并章节中某个正文标题段落应被结构化为 (number, title, level) */
    public static final class NormalizeApply {
        public String number;   // 规范编号，如 "3.4.1.1"
        public String title;    // 标题文本
        public int level;       // 层级 1-9
        public String normTitle; // 归一化标题（用于匹配）
        @Override public String toString() {
            return number + ". " + title + " (L" + level + ")";
        }
    }

    /** 流式抽取失败异常（调用方据此回退到整篇打开） */
    public static final class StreamingExtractException extends Exception {
        public StreamingExtractException(String msg) { super(msg); }
        public StreamingExtractException(String msg, Throwable cause) { super(msg, cause); }
    }
}
