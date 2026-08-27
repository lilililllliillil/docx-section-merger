package com.docxmerger.cases;

import com.docxmerger.normalizer.SourceHeadingNormalizer;
import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlCursor;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 源文档标题样式预规范化（SourceHeadingNormalizer）回归测试。
 *
 * <p>验证场景（对应截图中的真实问题）：</p>
 * <ol>
 *   <li>源文档中带重度 rPr 的真实标题 → 规范化后 rPr 被清除</li>
 *   <li>源文档中带加粗/大字号的"伪标题"正文 → 规范化后降级为普通正文</li>
 *   <li>干净文档不受影响</li>
 *   <li>规范化后再合并到目标文档，输出文件视觉一致</li>
 * </ol>
 */
class SourceHeadingNormalizerTest {

    private static final Path WORK_DIR = Path.of("work/test-output/SourceHeadingNormalizerTest");

    @org.junit.jupiter.api.BeforeAll
    static void setup() throws Exception {
        Files.createDirectories(WORK_DIR);
    }

    // ==================== 工具方法：创建合成文档 ====================

    /**
     * 创建一个模拟截图问题的合成源文档：
     * - L1 标题 "3 海易办移动端升级"：带 Heading1 pStyle + 重度 rPr（蓝/粗/Arial/18pt）
     * - L2 标题 "3.1.1.2.1 海易办移动端升级"：带 outlineLvl=4 + 微弱 rPr（小字号 9pt）
     * - L3 标题 "3.1.1.2.1.1 首页功能集合"：带 outlineLvl=5 + 微弱 rPr
     * - 正文段落 "1. 输入要素描述"：Normal 样式 + **加粗** + 大字号(14pt) ← 伪标题
     * - 正文段落 "输入画面设计"：Normal 样式 + **加粗** ← 伪标题
     * - 普通正文 "(此处描述...)"：无任何 rPr
     */
    private XWPFDocument createProblematicSourceDoc() throws Exception {
        XWPFDocument doc = new XWPFDocument();

        // --- L1 真实标题：重度格式化 ---
        XWPFParagraph h1 = doc.createParagraph();
        CTP ctp1 = h1.getCTP();
        CTPPr ppr1 = ctp1.addNewPPr();
        ppr1.addNewPStyle().setVal("Heading1");
        ppr1.addNewOutlineLvl().setVal(BigInteger.ZERO);
        XWPFRun r1 = h1.createRun();
        r1.setText("3 海易办移动端升级");
        applyHeavyFormatting(r1); // 蓝/粗/Arial/18pt

        // --- L2 真实标题：微弱格式化（比正文还小）---
        XWPFParagraph h2 = doc.createParagraph();
        CTP ctp2 = h2.getCTP();
        CTPPr ppr2 = ctp2.addNewPPr();
        ppr2.addNewOutlineLvl().setVal(BigInteger.valueOf(4)); // level 5 (0-indexed)
        XWPFRun r2 = h2.createRun();
        r2.setText("3.1.1.2.1 海易办移动端升级");
        applyWeakFormatting(r2); // 小字号 9pt

        // --- L3 真实标题：微弱格式化 ---
        XWPFParagraph h3 = doc.createParagraph();
        CTP ctp3 = h3.getCTP();
        CTPPr ppr3 = ctp3.addNewPPr();
        ppr3.addNewOutlineLvl().setVal(BigInteger.valueOf(5)); // level 6
        XWPFRun r3 = h3.createRun();
        r3.setText("3.1.1.2.1.1 首页功能集合");
        applyWeakFormatting(r3);

        // --- 伪标题 1："1. 输入要素描述" 加粗+大字号 ---
        XWPFParagraph ph1 = doc.createParagraph();
        XWPFRun pr1 = ph1.createRun();
        pr1.setText("1. 输入要素描述");
        applyPseudoHeadingFormatting(pr1); // bold + 14pt

        // --- 伪标题 2："输入画面设计" 加粗 ---
        XWPFParagraph ph2 = doc.createParagraph();
        XWPFRun pr2 = ph2.createRun();
        pr2.setText("输入画面设计");
        applyBoldOnly(pr2); // only bold

        // --- 普通正文 ---
        XWPFParagraph body = doc.createParagraph();
        XWPFRun br = body.createRun();
        br.setText("(此处描述输入界面的设计，包括各输入字段在界面上的位置、布局和交互方式)");

        return doc;
    }

    /**
     * 创建干净的目标文档（标准 Heading1~3 样式）。
     */
    private XWPFDocument createCleanTargetDoc() throws Exception {
        XWPFDocument doc = new XWPFDocument();

        // 目标 L1
        XWPFParagraph t1 = doc.createParagraph();
        t1.setStyle("Heading1");
        t1.createRun().setText("1 引言");

        // 目标 L2
        XWPFParagraph t2 = doc.createParagraph();
        t2.setStyle("Heading2");
        t2.createRun().setText("1.2 参考资料");

        return doc;
    }

    // ==================== 格式化辅助 ====================

    /** 模拟源文档标题的重度 run 格式化：蓝、粗体、Arial、18pt */
    private static void applyHeavyFormatting(XWPFRun run) {
        run.setBold(true);
        run.setColor("0000FF");       // 蓝色
        run.setFontFamily("Arial");
        run.setFontSize(18);           // 18pt (half-points: 36)
        run.setItalic(false);
    }

    /** 模拟源文档标题的微弱 run 格式化：小字号 9pt（比正文还小） */
    private static void applyWeakFormatting(XWPFRun run) {
        run.setFontSize(9);            // 9pt (half-points: 18) — 极小
        run.setColor("333333");        // 深灰
        run.setBold(false);
    }

    /** 模拟伪标题的 run 格式化：加粗 + 14pt 大字号 */
    private static void applyPseudoHeadingFormatting(XWPFRun run) {
        run.setBold(true);
        run.setFontSize(14);            // 14pt (half-points: 28) — 明显大于正文
    }

    /** 仅加粗（模拟"输入画面设计"） */
    private static void applyBoldOnly(XWPFRun run) {
        run.setBold(true);
    }

    // ==================== 断言辅助 ====================

    /** 检查段落的 run 是否包含指定属性 */
    private static boolean hasBold(XWPFParagraph para) {
        for (XWPFRun run : para.getRuns()) {
            if (run.isBold()) return true;
        }
        return false;
    }

    private static boolean hasLargeFont(XWPFParagraph para) {
        for (XWPFRun run : para.getRuns()) {
            // POI getFontSizeAsDouble() returns null if not set
            Double sz = run.getFontSizeAsDouble();
            if (sz != null && sz > 13.0) return true; // >13pt
        }
        // Fallback: check raw XML for w:sz element with val > 26 (half-points)
        try {
            CTP ctp = para.getCTP();
            if (ctp != null) {
                String xml = ctp.xmlText();
                java.util.regex.Pattern p = java.util.regex.Pattern.compile(
                        "w:sz\\s[^>]*w:val=\"(\\d+)\"");
                java.util.regex.Matcher m = p.matcher(xml);
                while (m.find()) {
                    try {
                        if (Integer.parseInt(m.group(1)) > 26) return true;
                    } catch (NumberFormatException ignored) {}
                }
            }
        } catch (Exception ignored) {}
        return false;
    }

    /** 检查段落是否有任何 rPr（用于验证是否被完全清除） */
    private static boolean hasAnyRPr(XWPFParagraph para) {
        try {
            CTP ctp = para.getCTP();
            if (ctp == null) return false;
            for (CTR run : ctp.getRList()) {
                if (run.isSetRPr()) return true;
            }
        } catch (Exception ignored) {}
        return false;
    }

    // ==================== 测试用例 ====================

    @org.junit.jupiter.api.Test
    void testRealHeadingsGetRPrStripped() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();

        // 验证前：标题有重度 rPr
        var paras = doc.getParagraphs();
        assertTrue(hasAnyRPr(paras.get(0)), "L1 标题应有 rPr（规范化前）");
        assertTrue(hasAnyRPr(paras.get(1)), "L2 标题应有 rPr（规范化前）");
        assertTrue(hasAnyRPr(paras.get(2)), "L3 标题应有 rPr（规范化前）");

        // 执行规范化
        int[] result = SourceHeadingNormalizer.normalize(doc);
        assertEquals(3, result[0], "应清理 3 个标题的 rPr");

        // 验证后：标题 rPr 应被清除
        assertFalse(hasAnyRPr(paras.get(0)), "L1 标题 rPr 应被清除");
        assertFalse(hasAnyRPr(paras.get(1)), "L2 标题 rPr 应被清除");
        assertFalse(hasAnyRPr(paras.get(2)), "L3 标题 rPr 应被清除");

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testPseudoHeadingsGetDemoted() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();
        var paras = doc.getParagraphs();

        // 验证前：伪标题有加粗/大字号
        assertTrue(hasBold(paras.get(3)), "伪标题1 '输入要素描述' 应有加粗（规范化前）");
        assertTrue(hasLargeFont(paras.get(3)), "伪标题1 '输入要素描述' 应有大字号（规范化前）");
        assertTrue(hasBold(paras.get(4)), "伪标题2 '输入画面设计' 应有加粗（规范化前）");

        // 执行规范化
        int[] result = SourceHeadingNormalizer.normalize(doc);
        assertEquals(3, result[0], "应清理 3 个真实标题的 rPr");
        // 测试文档中的伪标题没有 outlineLvl，因此移除数为 0；
        // 新语义：保留伪标题的加粗/大字号，只确保它们不被识别为章节标题。
        assertEquals(0, result[1], "测试文档伪标题无 outlineLvl 可移除");

        // 验证后：伪标题的加粗和大字号应被保留（正文小标题视觉格式保留）
        assertTrue(hasBold(paras.get(3)), "伪标题1 '输入要素描述' 加粗应保留");
        assertTrue(hasLargeFont(paras.get(3)), "伪标题1 '输入要素描述' 大字号应保留");
        assertTrue(hasBold(paras.get(4)), "伪标题2 '输入画面设计' 加粗应保留");

        // 文本内容不变
        assertEquals("1. 输入要素描述", paras.get(3).getText().trim());
        assertEquals("输入画面设计", paras.get(4).getText().trim());

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testNormalBodyUnaffected() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();
        var paras = doc.getParagraphs();

        // 普通正文是最后一个段落
        XWPFParagraph body = paras.get(5);
        String bodyText = body.getText().trim();
        assertTrue(bodyText.startsWith("(此处描述"));

        // 执行规范化
        SourceHeadingNormalizer.normalize(doc);

        // 正文文本不变
        assertEquals(bodyText, body.getText().trim(),
                "普通正文文本不应被修改");

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testIdempotent() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();

        // 第一次规范化
        int[] r1 = SourceHeadingNormalizer.normalize(doc);
        // 第二次规范化（幂等）
        int[] r2 = SourceHeadingNormalizer.normalize(doc);

        // 第二次应无操作（已经干净了）
        assertEquals(0, r2[0], "第二次不应再清理标题 rPr");
        assertEquals(0, r2[1], "第二次不应再降级伪标题");

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testIsPseudoHeadingDetection() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();
        var paras = doc.getParagraphs();

        // 伪标题检测
        assertTrue(SourceHeadingNormalizer.isPseudoHeading(paras.get(3)),
                "'1. 输入要素描述' 应被识别为伪标题");
        assertTrue(SourceHeadingNormalizer.isPseudoHeading(paras.get(4)),
                "'输入画面设计' 应被识别为伪标题");

        // 真实标题不是伪标题（它们会被 detectHeadingLevel 识别走）
        assertFalse(SourceHeadingNormalizer.isPseudoHeading(paras.get(0)),
                "L1 真实标题不应被误判为伪标题");
        assertFalse(SourceHeadingNormalizer.isPseudoHeading(paras.get(5)),
                "普通长正文不应被误判为伪标题");

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testCleanDocumentNoOp() throws Exception {
        // 完全干净的文档：无任何 rPr
        XWPFDocument doc = new XWPFDocument();
        XWPFParagraph p1 = doc.createParagraph();
        p1.setStyle("Heading1");
        p1.createRun().setText("Clean Heading");
        XWPFParagraph p2 = doc.createParagraph();
        p2.createRun().setText("Clean body text with no formatting at all.");

        int[] result = SourceHeadingNormalizer.normalize(doc);
        assertEquals(0, result[0], "干净文档无标题 rPr 可清");
        assertEquals(0, result[1], "干净文档无伪标题可降级");

        doc.close();
    }

    @org.junit.jupiter.api.Test
    void testNormalizeAndSaveRoundtrip() throws Exception {
        XWPFDocument doc = createProblematicSourceDoc();
        Path outPath = WORK_DIR.resolve("normalized_source.docx");

        // 规范化
        SourceHeadingNormalizer.normalize(doc);

        // 写出并重新打开（验证序列化/反序列化后状态保持）
        try (FileOutputStream fos = new FileOutputStream(outPath.toFile())) {
            doc.write(fos);
        }
        doc.close();

        // 重新打开验证
        XWPFDocument reloaded;
        try (FileInputStream fis = new FileInputStream(outPath.toFile())) {
            reloaded = new XWPFDocument(fis);
        }

        var paras = reloaded.getParagraphs();
        // 标题 rPr 已清（POI 可能重建空 rPr，但不应有真实属性）
        for (int i = 0; i < 3; i++) {
            XWPFParagraph hp = paras.get(i);
            for (XWPFRun run : hp.getRuns()) {
                if (run.isBold()) fail("标题 " + i + " 不应有加粗");
                Double sz = run.getFontSizeAsDouble();
                if (sz != null && sz > 14.0) fail("标题 " + i + " 不应有超大字号: " + sz);
            }
        }
        // 伪标题保持加粗（正文小标题视觉格式保留）
        assertTrue(hasBold(paras.get(3)), "重开后伪标题1 应保留加粗");
        assertTrue(hasBold(paras.get(4)), "重开后伪标题2 应保留加粗");

        reloaded.close();
    }

    // ==================== 顶层短标签标题检测（供合并环节下沉一级）===================

    /** 创建一个指定层级的 HeadingN 标题段落文档（无 rPr） */
    private XWPFDocument makeHeadingN(String text, int level) throws Exception {
        XWPFDocument doc = new XWPFDocument();
        XWPFParagraph h = doc.createParagraph();
        CTP ctp = h.getCTP();
        CTPPr ppr = ctp.addNewPPr();
        ppr.addNewPStyle().setVal("Heading" + level);
        ppr.addNewOutlineLvl().setVal(BigInteger.valueOf(level - 1));
        h.createRun().setText(text);
        return doc;
    }

    private XWPFDocument makeHeading1(String text) throws Exception {
        return makeHeadingN(text, 1);
    }

    @org.junit.jupiter.api.Test
    void testIsTopLevelShortLabelDetection() throws Exception {
        // —— 应命中（误标成顶层的顿号短标签）——
        XWPFDocument a = makeHeading1("2、输入要素描述");
        assertTrue(SourceHeadingNormalizer.isTopLevelShortLabel(a.getParagraphs().get(0)), "顿号编号短标签应命中");
        XWPFDocument b = makeHeading1("1、输入画面设计");
        assertTrue(SourceHeadingNormalizer.isTopLevelShortLabel(b.getParagraphs().get(0)), "顿号编号短标签应命中");
        XWPFDocument c = makeHeading1("1、功能描述");
        assertTrue(SourceHeadingNormalizer.isTopLevelShortLabel(c.getParagraphs().get(0)), "顿号编号短标签应命中");

        // —— 不应误伤（真实章节）——
        XWPFDocument d = makeHeading1("13. 输出要素描述");
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(d.getParagraphs().get(0)),
                "点编号的真实章节不应下沉");
        XWPFDocument e = makeHeading1("首页功能集合");
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(e.getParagraphs().get(0)),
                "无顿号的真实章节不应下沉");
        XWPFDocument f = makeHeading1("3 海易办移动端升级");
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(f.getParagraphs().get(0)),
                "'数字+空格'编号前缀不应下沉");
        XWPFDocument g = makeHeading1("总体设计");
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(g.getParagraphs().get(0)),
                "无顿号的真实顶层章节（如总体设计）不应下沉");
        XWPFDocument h2 = makeHeading1("第三章 详细设计说明书与接口约束规则说明");
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(h2.getParagraphs().get(0)),
                "超长标题不应下沉");

        // 非顶层（level 2）不应下沉
        XWPFDocument h = makeHeadingN("2、输入要素描述", 2);
        assertFalse(SourceHeadingNormalizer.isTopLevelShortLabel(h.getParagraphs().get(0)),
                "非顶层标题不应下沉");

        a.close(); b.close(); c.close(); d.close(); e.close(); f.close(); g.close(); h2.close(); h.close();
    }
}
