package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 反向合并回归：把真实 3.docx 内容合并到「类 2.docx」目标（heading 1-9 样式 + 样式级 outlineLvl，
 * 但【无 toc 1-4 样式】、id=9=heading9、id=12/13=表格样式）。这正是 3.docx→2.docx 反向合并触发
 * 序号丢失的真实条件：源 3.docx 的 toc N 样式（id 9/12/13/14）在 2.docx 中落到完全不同的样式含义。
 *
 * 验证：合并后源章节的文本编号（如 "2.1"）不应丢失。
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class ReverseMergeRealTest {

    private static final String DOC3 = TestFiles.DOC3;

    /** 构建「类 2.docx」目标：heading 1-9（样式级 outlineLvl），复刻 2.docx 的样式表结构
     *  （id 1/21/31/4/5/6/7/8/9，无 toc 1-4 样式）。 */
    private Path buildTwoLikeTarget() throws Exception {
        Path out = Files.createTempFile("two-like", ".docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            // heading 1-9：id 1,21,31,4,5,6,7,8,9，样式级 outlineLvl（与 2.docx 一致）
            addHeadingStyle(doc, "1", "heading 1", 0);
            addHeadingStyle(doc, "21", "heading 2", 1);
            addHeadingStyle(doc, "31", "heading 3", 2);
            addHeadingStyle(doc, "4", "heading 4", 3);
            addHeadingStyle(doc, "5", "heading 5", 4);
            addHeadingStyle(doc, "6", "heading 6", 5);
            addHeadingStyle(doc, "7", "heading 7", 6);
            addHeadingStyle(doc, "8", "heading 8", 7);
            addHeadingStyle(doc, "9", "heading 9", 8);

            // 目标自身内容：1. 引言 / 1.1 子节，用于作为插入锚点
            addHeading(doc, "1", "引言");
            addHeading(doc, "21", "1.1 背景说明");
            addBody(doc, "这是 2.docx 风格目标文档的正文段落。");
            addHeading(doc, "1", "2 现状");
            addBody(doc, "目标文档第二章正文。");

            try (FileOutputStream fos = new FileOutputStream(out.toFile())) {
                doc.write(fos);
            }
        }
        return out;
    }

    private static void addHeadingStyle(XWPFDocument doc, String id, String name, int outlineLevel0) {
        XWPFStyles styles = doc.createStyles();
        CTStyle ct = CTStyle.Factory.newInstance();
        ct.setType(STStyleType.PARAGRAPH);
        ct.setStyleId(id);
        ct.addNewName().setVal(name);
        ct.addNewPPr().addNewOutlineLvl().setVal(BigInteger.valueOf(outlineLevel0));
        styles.addStyle(new XWPFStyle(ct));
    }

    private void addHeading(XWPFDocument doc, String styleId, String text) {
        XWPFParagraph p = doc.createParagraph();
        p.setStyle(styleId);
        p.createRun().setText(text);
    }

    private void addBody(XWPFDocument doc, String text) {
        XWPFParagraph p = doc.createParagraph();
        p.createRun().setText(text);
    }

    private Path normalize3() throws Exception {
        Path out = Files.createTempFile("n3", ".docx");
        DocxNormalizer.normalize(DOC3, out.toString());
        return out;
    }

    private String fullText(Path p) throws Exception {
        StringBuilder sb = new StringBuilder();
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            for (IBodyElement e : doc.getBodyElements()) {
                if (e instanceof XWPFParagraph) sb.append(((XWPFParagraph) e).getText()).append("\n");
            }
        }
        return sb.toString();
    }

    /** 反向合并：规范化后的 3.docx 2.1 项目建设目标 → 类 2.docx 目标（SIBLING 插入到 1.1 之后） */
    @Test
    void reverseMergeProjectGoalIntoTwoLikeTarget() throws Exception {
        Path target = buildTwoLikeTarget();
        Path n3 = normalize3();
        Path merged = com.docxmerger.util.TestOutput.doc("ReverseMergeRealTest", "merged");
        MergePlan plan = new MergePlan(target, merged);
        plan.addRule(new MergeRule(n3, "2.1", "1.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        String text = fullText(merged);
        dumpHeadings(merged);

        SectionNode root = SectionTreeBuilder.build(openDoc(merged));

        // 1) 源章节确实合并进来，且重编号为 1.2（插在 1.1 之后）
        SectionNode ch = root.findByNumber("1.2");
        assertNotNull(ch, "应存在重编号后的 1.2 章（来自 3.docx 2.1）");
        assertTrue(ch.getHeadingText().contains("项目建设目标"),
            "1.2 标题应包含 '项目建设目标'，实际: " + ch.getHeadingText());
        // 2) 关键回归：文本编号不应丢失 —— 落盘后的【真实段落文本】应以 '1.2' 开头
        //    （getHeadingText() 返回的是去前缀编号的纯净标题，故此处取实时段落文本断言）。
        String liveText = ch.getHeadingParagraph() != null ? ch.getHeadingParagraph().getText() : "";
        System.out.println("[ReverseMergeRealTest] 1.2 实时段落文本 = [" + liveText + "]");
        assertTrue(liveText.trim().startsWith("1.2"),
            "重编号后标题应以 '1.2' 开头（序号未丢失），实际: " + liveText);

        // 3) 正文内容随章节迁移
        assertTrue(text.contains("项目建设目标"), "合并后应包含 '项目建设目标' 正文片段");
    }

    /**
     * 反向合并（GUI 默认路径：不规范化源文档，normalizeSources=false）。
     * 直接用【原始】3.docx（标题文本无编号、仅靠样式自动编号）合并进“类 2.docx”目标
     * （标题样式无 numId、仅靠文本编号），精确复现用户报告的“序号全部丢失”场景：
     * 此时源标题文本无编号、目标样式也无自动编号 → 合并后既无文本编号又无自动编号。
     * 验证：renumber 阶段应按章节树位置【注入】文本编号，使合并后标题以 '1.2' 开头。
     */
    @Test
    void reverseMergeRawThreeNoNormalize() throws Exception {
        Path target = buildTwoLikeTarget();
        Path merged = com.docxmerger.util.TestOutput.doc("ReverseMergeRealTest", "merged-raw");
        MergePlan plan = new MergePlan(target, merged);
        plan.addRule(new MergeRule(Path.of(DOC3), "2.1", "1.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        dumpHeadings(merged);
        SectionNode root = SectionTreeBuilder.build(openDoc(merged));

        SectionNode ch = root.findByNumber("1.2");
        assertNotNull(ch, "应存在重编号后的 1.2 章（来自原始 3.docx 2.1）");
        String liveText = ch.getHeadingParagraph() != null ? ch.getHeadingParagraph().getText() : "";
        System.out.println("[ReverseMergeRealTest] 原始3.docx合并 1.2 实时段落文本 = [" + liveText + "]");
        assertTrue(liveText.trim().startsWith("1.2"),
            "GUI默认(不规范化)反向合并后标题应以 '1.2' 开头（序号未丢失），实际: " + liveText);
        assertTrue(liveText.contains("项目建设目标"),
            "1.2 标题应包含 '项目建设目标'，实际: " + liveText);
    }

    /** 调试：打印文档所有真实标题段落的文本 / pStyle / outlineLvl */
    private void dumpHeadings(Path p) throws Exception {
        try (XWPFDocument d = openDoc(p)) {
            System.out.println("[ReverseMergeRealTest] === 标题清单 " + p.getFileName() + " ===");
            for (XWPFParagraph para : d.getParagraphs()) {
                CTP ctp = para.getCTP();
                boolean isHeading = (ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl());
                if (!isHeading) continue;
                String sid = ctp.getPPr().isSetPStyle() ? ctp.getPPr().getPStyle().getVal() : "?";
                long ol = ctp.getPPr().getOutlineLvl().getVal().longValue();
                System.out.println("  [lvl=" + (ol + 1) + " pStyle=" + sid + "] text=[" + para.getText() + "]");
            }
        }
    }

    /** 调试用：直接看规范化后 3.docx 的 2.1 章节标题文本，确认 normalize 是否保留了编号 */
    @Test
    void inspectNormalized3Heading() throws Exception {
        Path n3 = normalize3();
        SectionNode root = SectionTreeBuilder.build(openDoc(n3));
        SectionNode ch = root.findByNumber("2.1");
        assertNotNull(ch, "规范化后 3.docx 应存在 2.1 章");
        System.out.println("[ReverseMergeRealTest] 规范化后 2.1 标题 = " + ch.getHeadingText());
        assertTrue(ch.getHeadingText().contains("项目建设目标"), "应包含 '项目建设目标'");
    }

    private XWPFDocument openDoc(Path p) throws Exception {
        return new XWPFDocument(new FileInputStream(p.toFile()));
    }
}
