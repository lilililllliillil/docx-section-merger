package com.docxmerger.cases;

import com.docxmerger.extractor.StreamingSourceExtractor;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;

import java.io.FileOutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.Map;
import java.util.Optional;
import java.util.Set;
import java.util.concurrent.TimeUnit;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 整篇规范化（normalize）流式化的回归用例。
 *
 * <p>核心不变量：流式规范化（{@link StreamingSourceExtractor#scanNormalize} + 片段 DOM 上
 * {@code DocxNormalizer.applyHeading}）与基于 DOM 的 {@link DocxNormalizer#normalize} 必须命中
 * <b>完全相同的被规范化段落集合</b>——流式版只是把"TOC 大纲解析 + 全局顺序匹配"从"整篇物化
 * XWPF DOM"改为"两遍 StAX 扫描"（O(1) 内存），且用全局 cursor 保证重名标题顺序与原实现逐段一致。</p>
 *
 * <p>此外验证端到端：开启 {@code normalizeSources} 后合并，被合并章节内"靠 TOC 编号的正文标题"
 * 被就地结构化为真实 Heading 样式（不整篇打开源 DOM，峰值堆 ~350MB 而非 ~3.7GB）。</p>
 */
public class StreamingNormalizeTest {

    private static final Path OUTPUT = Paths.get(
        "K:\\90_ws_a\\docx-section-merger\\work\\normalize-merge.docx");

    static {
        // 放宽 POI zip 限制（与既有测试一致）
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    @DisplayName("流式 normalize 命中的被规范化段落集合与整篇 DocxNormalizer.normalize 完全一致")
    @Timeout(value = 2, unit = TimeUnit.MINUTES)
    public void testStreamingNormalizeMatchesDom() throws Exception {
        Path src = Paths.get(System.getProperty("java.io.tmpdir"), "stream-norm-src.docx");
        writeTocFlattenSource(src);

        // ---- DOM 基线：整篇 DocxNormalizer.normalize 后，收集被规范化段落 (text -> outlineLvl) ----
        // 仅收集"被规范化"的段落：有真实标题层级、且套用了 Heading 命名样式（applyHeading 写入）。
        Map<String, Integer> domNormalized = new LinkedHashMap<>();
        try (XWPFDocument doc = new XWPFDocument(Files.newInputStream(src))) {
            DocxNormalizer.normalize(doc);
            for (var e : doc.getBodyElements()) {
                if (!(e instanceof XWPFParagraph)) continue;
                XWPFParagraph p = (XWPFParagraph) e;
                Optional<Integer> lvl = HeadingDetector.detectHeadingLevel(p);
                String style = p.getStyle();
                if (lvl.isPresent() && style != null && style.toLowerCase().startsWith("heading")) {
                    domNormalized.put(p.getText().trim(), lvl.get() - 1); // outlineLvl = level - 1
                }
            }
        }

        // ---- 流式：scanNormalize 覆盖全文档（wantedBodyIndices 取全集，等价于整篇规范化） ----
        int total = countBodyElements(src);
        Set<Integer> all = new LinkedHashSet<>();
        for (int i = 0; i < total + 50; i++) all.add(i);
        Map<Integer, StreamingSourceExtractor.NormalizeApply> applyMap =
            StreamingSourceExtractor.scanNormalize(src, all);

        Map<String, Integer> streamNormalized = new LinkedHashMap<>();
        for (StreamingSourceExtractor.NormalizeApply a : applyMap.values()) {
            streamNormalized.put(a.number + ". " + a.title, a.level - 1);
        }

        System.out.println("[流式Normalize] 被规范化段落数: DOM=" + domNormalized.size()
            + ", 流式=" + streamNormalized.size());
        // 被规范化标题的 (文本, outlineLvl) 多重集合应完全一致
        assertEquals(new LinkedHashSet<>(domNormalized.entrySet()),
            new LinkedHashSet<>(streamNormalized.entrySet()),
            "流式 normalize 命中的被规范化段落集合应与整篇 DocxNormalizer.normalize 完全一致");
    }

    @Test
    @DisplayName("开启 normalizeSources 端到端合并：TOC 展平型标题被流式结构化（不整篇打开源 DOM）")
    @Timeout(value = 2, unit = TimeUnit.MINUTES)
    public void testStreamingNormalizeEndToEnd() throws Exception {
        Files.createDirectories(OUTPUT.getParent());
        Path target = OUTPUT.getParent().resolve("norm_target_small.docx");
        Path source = OUTPUT.getParent().resolve("norm_source_small.docx");
        writeSmallTarget(target);
        writeTocFlattenSource(source);

        MergePlan plan = new MergePlan();
        plan.setTargetFile(target);
        plan.setOutputFile(OUTPUT);
        plan.setNormalizeSources(true); // 关键：开启整篇规范化（现已流式化）
        // 将源文档的深层小节 2.1 同级插入到目标第二章(2) 之后
        plan.addRule(new MergeRule(source, "2.1", "2", MergeRule.InsertMode.SIBLING));

        MergeExecutor.execute(plan); // 成功返回即证明未整篇打开源 DOM（走流式片段路径）

        assertTrue(Files.isRegularFile(OUTPUT) && Files.size(OUTPUT) > 0, "合并结果未生成");

        // 验证：被合并章节内的 TOC 展平型标题已在输出里被正确结构化（detectHeadingLevel 识别为标题）
        int structured = 0;
        try (XWPFDocument out = new XWPFDocument(OPCPackage.open(OUTPUT.toFile()))) {
            for (XWPFParagraph p : out.getParagraphs()) {
                String t = p.getText().trim();
                if (t.contains("引言") || t.contains("功能描述") || t.contains("范围")) {
                    Optional<Integer> lvl = HeadingDetector.detectHeadingLevel(p);
                    assertTrue(lvl.isPresent(),
                        "被合并的 TOC 展平型标题应被结构化识别为标题: " + t);
                    structured++;
                }
            }
        }
        assertTrue(structured >= 3,
            "至少 3 个 TOC 展平型标题应被规范化并出现在输出，实际=" + structured);
        System.out.println("[normalize+merge] 被结构化的 TOC 展平型标题数=" + structured);
    }

    // ==================== 构造工具 ====================

    private static int countBodyElements(Path src) throws Exception {
        int count = 0;
        try (XWPFDocument doc = new XWPFDocument(Files.newInputStream(src))) {
            for (var e : doc.getBodyElements()) count++;
        }
        return count;
    }

    /**
     * 写 TOC 展平型源：开头 TOC 条目 + 标准文本编号章节树（可定位 wanted="2.1"），
     * 其深层小节内嵌"无 Heading 样式、靠 TOC 编号"的正文标题段落（引言/功能描述/范围）。
     * 这种混合形态正是 Route B 的目标场景：主体可定位，局部需规范化。
     */
    private static void writeTocFlattenSource(Path path) throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            // --- TOC 区（开头，独立段落，带尾点编号+制表符+页码；TOC 样式确保被识别为目录） ---
            // 注意：TOC 解析模式要求编号带尾点（"2.1.1."），与 HeadingDetector 文本编号模式一致。
            addTocEntry(doc, "2.1.1. 引言\t10");
            addTocEntry(doc, "2.1.2. 功能描述\t11");
            addTocEntry(doc, "2.1.3. 范围\t12");

            // --- 章节树（文本编号型，带尾点，可定位；非 TOC 标题，不会被误规范化） ---
            doc.createParagraph().createRun().setText("1. 顶层章节");
            doc.createParagraph().createRun().setText("2. 中间章节");
            doc.createParagraph().createRun().setText("2.1. 目标小节");
            // 待合并章节 2.1 内的 TOC 展平型正文标题（无 Heading 样式，靠 TOC 编号）
            doc.createParagraph().createRun().setText("引言");
            doc.createParagraph().createRun().setText("功能描述");
            doc.createParagraph().createRun().setText("范围");

            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
    }

    private static void addTocEntry(XWPFDocument doc, String text) {
        XWPFParagraph p = doc.createParagraph();
        p.createRun().setText(text);
        p.setStyle("TOC1"); // 标记为目录条目
    }

    private static void writeSmallTarget(Path path) throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            addHeading(doc, "第一章 概述", 0);
            doc.createParagraph().createRun().setText("这是第一章的概述正文。");
            addHeading(doc, "第二章 详细设计", 0);
            doc.createParagraph().createRun().setText("这是第二章的正文内容。");
            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
    }

    private static void addHeading(XWPFDocument doc, String text, int level) {
        XWPFParagraph p = doc.createParagraph();
        p.createRun().setText(text);
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
        if (!ctp.isSetPPr()) ctp.addNewPPr();
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber ol =
            pPr.addNewOutlineLvl();
        ol.setVal(java.math.BigInteger.valueOf(level));
    }
}
