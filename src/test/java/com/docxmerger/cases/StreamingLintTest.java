package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.extractor.StreamingSourceExtractor;
import com.docxmerger.lint.DocxLinter;
import com.docxmerger.lint.LintFinding;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.List;
import java.util.Set;
import java.util.concurrent.TimeUnit;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 合并前预检（lint）流式化的回归用例。
 *
 * <p>核心不变量：流式 lint（{@link StreamingSourceExtractor#lintSource}）与基于 DOM 的
 * {@link DocxLinter} 必须命中<b>完全相同数量</b>的误标正文标题段落——流式版只是把检测从
 * "整篇物化 XWPF DOM" 改为 "单次 StAX 扫描"，检测逻辑逐字复刻，不应改变任何判定结果。</p>
 *
 * <p>此外验证端到端降级：流式抽取片段时，误标段落被就地写入 outlineLvl=9（等价于
 * DocxLinter.normalize），使其不再被提升为顶层章节、从根源杜绝合并膨胀。</p>
 *
 * <p>源文件为桌面真实文件：<user>/Desktop/2.docx。</p>
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class StreamingLintTest {

    private static final Path DESKTOP_2 = Paths.get(TestFiles.DOC2);

    static {
        // 2.docx 内部 zip 条目远超 POI 默认上限 1000，必须在打开前放宽限制
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    @DisplayName("流式 lint 命中的误标段落数与 DocxLinter 完全一致（2.docx）")
    @Timeout(value = 10, unit = TimeUnit.MINUTES)
    public void testStreamingLintMatchesDom() throws Exception {
        assertTrue(Files.isRegularFile(DESKTOP_2), "需要桌面 2.docx 源文件: " + DESKTOP_2);

        // DOM 基线
        long domMis;
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(DESKTOP_2.toFile()))) {
            List<LintFinding> findings = DocxLinter.lint(doc);
            domMis = findings.stream()
                .filter(f -> f.type == LintFinding.Type.MISLABELED_BODY_HEADING)
                .count();
        }

        // 流式（不构建 DOM）
        Set<Integer> streamMis = StreamingSourceExtractor.lintSource(DESKTOP_2).mislabeledBodyIndices;

        System.out.println("[流式Lint] 2.docx 误标段落数: DOM=" + domMis + ", 流式=" + streamMis.size());
        assertTrue(domMis >= 5,
            "DOM 基线应至少命中 5 处误标正文标题（2.docx 合并膨胀的真实根因），实际=" + domMis);
        // 命中集合相同 → 数量相等（body 序号编号方案不同，但命中的段落集合一致）
        assertEquals(domMis, (long) streamMis.size(),
            "流式 lint 误标段落数应与 DocxLinter 完全一致（检测逻辑逐字复刻）");
    }

    @Test
    @DisplayName("流式 lint + 片段降级：误标段落被写入 outlineLvl=9")
    @Timeout(value = 2, unit = TimeUnit.MINUTES)
    public void testStreamingLintInjectsOutlineLvl9() throws Exception {
        // 合成小文档：深层小节(3.2.1.2.2.8) 内嵌多个误标标签（与 DocxLintMergeRegressionTest 同形态），
        // 避免 forked VM 内存压力且可独立验证 injectOutlineLvl9 接线。
        Path src = Paths.get(System.getProperty("java.io.tmpdir"), "stream-lint-src.docx");
        writeSmallSourceWithMislabels(src);

        Set<Integer> mis = StreamingSourceExtractor.lintSource(src).mislabeledBodyIndices;
        System.out.println("[流式Lint] 合成文档误标段落数=" + mis.size());
        // 注：合成文档末尾的 3 个连续 level-1 误标标签会互相弹出标题栈，仅首个能维持
        // 嵌套深度 ≥3（与 DocxLinter 行为一致）；这也是 testStreamingLintMatchesDom 用真实
        // 2.docx 验证"流式=DOM"的原因。此处只需验证"被检出的误标段落确实被流式降级"。
        assertTrue(mis.size() >= 1, "合成文档应检出 ≥1 处误标，实际=" + mis.size());

        // 抽取含误标段落的深层小节，流式 lint 应就地降级 outlineLvl=9
        XWPFDocument frag = StreamingSourceExtractor.extractSection(src, "3.2.1.2.2.8", mis);
        int outline9 = 0;
        for (XWPFParagraph p : frag.getParagraphs()) {
            if (outlineOf(p) == 9) outline9++;
        }
        System.out.println("[流式Lint] 片段内 outlineLvl=9 段落数=" + outline9);
        assertTrue(outline9 >= 1,
            "片段中应至少 1 个被降级为 outlineLvl=9 的误标标签，实际=" + outline9);
    }

    /** 写一个小源文档：一个深层小节(3.2.1.2.2.8) 内部嵌多个误标标签("1. 输入要素描述" 等)。 */
    private static void writeSmallSourceWithMislabels(Path path) throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            // 建一棵足够深的章节树，使误标标签物理嵌套达到深度 ≥ 3
            addHeading(doc, "3. 顶层", 0);
            addHeading(doc, "3.2. 二级", 1);
            addHeading(doc, "3.2.1. 三级", 2);
            addHeading(doc, "3.2.1.2. 四级", 3);
            addHeading(doc, "3.2.1.2.2. 五级", 4);
            addHeading(doc, "3.2.1.2.2.8. 六级小节", 5); // 待抽取/合并的深层小节
            // 嵌套在六级小节内的误标正文标签（浅声明 1. + 深嵌套）：
            doc.createParagraph().createRun().setText("1. 输入要素描述");
            doc.createParagraph().createRun().setText("2. 输出要素描述");
            doc.createParagraph().createRun().setText("3. 功能描述");
            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
    }

    /** 用 outlineLvl 写一个标准标题（层级 0=Heading1）。 */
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

    /** 直接读 CTP 的 outlineLvl（无则返回 -1）。 */
    private static int outlineOf(XWPFParagraph p) {
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
        if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
            return ctp.getPPr().getOutlineLvl().getVal().intValue();
        }
        return -1;
    }
}
