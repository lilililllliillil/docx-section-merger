package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.util.TestOutput;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.math.BigInteger;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 复现用户的真实投诉：源文档深层标题（如 "3.1.1.2.1 海易办移动端升级"，样式=标题5=heading5）
 * 合并进目标后，应平移到目标对应层级、并采用目标文档该层级真实标题样式
 * （本例中目标 heading2 的 styleId 为 "4"，不再是源文档的 "5"/标题5）。
 *
 * 同时验证：合并后【不】会因层级错配而产生多余的顶层章节（章节数不异常膨胀）。
 */
public class DeepHeadingStyleTest {

    /** 在文档中添加一个段落样式（标题样式），并设定其 outlineLvl 与大纲级别 */
    private static void addHeadingStyle(XWPFDocument doc, String id, String name, int outlineLevel0) {
        XWPFStyles styles = doc.createStyles();
        CTStyle ct = CTStyle.Factory.newInstance();
        ct.setType(STStyleType.PARAGRAPH);
        ct.setStyleId(id);
        ct.addNewName().setVal(name);
        CTPPrGeneral pPr = ct.addNewPPr();
        CTDecimalNumber ol = pPr.addNewOutlineLvl();
        ol.setVal(BigInteger.valueOf(outlineLevel0));
        styles.addStyle(new XWPFStyle(ct));
    }

    private static XWPFParagraph addHeading(XWPFDocument doc, String styleId, String text) {
        XWPFParagraph p = doc.createParagraph();
        p.setStyle(styleId);
        XWPFRun r = p.createRun();
        r.setText(text);
        return p;
    }

    private static XWPFParagraph addBody(XWPFDocument doc, String text) {
        XWPFParagraph p = doc.createParagraph();
        XWPFRun r = p.createRun();
        r.setText(text);
        return p;
    }

    /** 构建目标文档（模拟用户 4.docx 的数字 styleId：3=H1,4=H2,5=H3,6=H4） */
    private Path buildTarget() throws Exception {
        Path p = TestOutput.doc("DeepHeadingStyleTest", "target");
        try (XWPFDocument doc = new XWPFDocument()) {
            addHeadingStyle(doc, "3", "标题1", 0); // H1
            addHeadingStyle(doc, "4", "标题2", 1); // H2
            addHeadingStyle(doc, "5", "标题3", 2); // H3
            addHeadingStyle(doc, "6", "标题4", 3); // H4

            addHeading(doc, "3", "1 第一章");
            addHeading(doc, "4", "1.1 背景");          // level2，styleId=4
            addBody(doc, "第一章背景正文");
            addHeading(doc, "3", "2 第二章");
            addHeading(doc, "3", "3 第三章");
            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    /** 构建源文档：深层标题 "3.1.1.2.1 海易办移动端升级" 使用 styleId "5"（标题5=heading5） */
    private Path buildSource() throws Exception {
        Path p = TestOutput.doc("DeepHeadingStyleTest", "source");
        try (XWPFDocument doc = new XWPFDocument()) {
            addHeadingStyle(doc, "3", "标题1", 0); // H1
            addHeadingStyle(doc, "4", "标题2", 1); // H2
            addHeadingStyle(doc, "5", "标题5", 4); // H5（深层标题用此）
            addHeadingStyle(doc, "6", "标题4", 3); // H4
            addHeadingStyle(doc, "7", "标题3", 2); // H3

            addHeading(doc, "3", "3 第三章");
            addHeading(doc, "4", "3.1 第一节");
            addHeading(doc, "7", "3.1.1 第一小节");
            addHeading(doc, "6", "3.1.1.2 第二小点");
            addHeading(doc, "5", "3.1.1.2.1 海易办移动端升级"); // ★ 深层标题，样式=标题5
            addBody(doc, "海易办移动端升级的详细设计内容");

            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    @Test
    void deepHeadingAdoptsTargetStyle() throws Exception {
        Path target = buildTarget();
        Path source = buildSource();
        Path merged = TestOutput.doc("DeepHeadingStyleTest", "merged");

        MergePlan plan = new MergePlan(target, merged);
        plan.addRule(new MergeRule(source, "3.1.1.2.1", "1.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        // ---- 断言 1：结构正确，合并后存在 "1.2 海易办移动端升级"（作为 1.1 的同级）----
        SectionNode root;
        try (XWPFDocument d = new XWPFDocument(new FileInputStream(merged.toFile()))) {
            root = SectionTreeBuilder.build(d);
        }
        SectionNode inserted = root.findByNumber("1.2");
        assertNotNull(inserted, "合并后应存在重编号为 1.2 的插入章节");
        assertTrue(inserted.getHeadingText().contains("海易办移动端升级"),
                "1.2 应为 '海易办移动端升级'，实际: " + inserted.getHeadingText());
        assertEquals(2, inserted.getHeadingLevel(),
                "插入章节应为 level2（与目标 1.1 同级），实际 level=" + inserted.getHeadingLevel());

        // ---- 断言 2（核心）：插入标题的 pStyle 必须是目标 heading2 的样式 id "4" ----
        try (XWPFDocument d = new XWPFDocument(new FileInputStream(merged.toFile()))) {
            boolean found = false;
            for (XWPFParagraph para : d.getParagraphs()) {
                if (para.getText() == null || !para.getText().contains("海易办移动端升级")) {
                    continue;
                }
                CTP ctp = para.getCTP();
                // 仅对“真实标题段落”断言：正文段落（如“海易办移动端升级的详细设计内容”）
                // 也含该子串但无 outlineLvl，若一并断言会误命中。真实标题带有 outlineLvl。
                if (!(ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl())) {
                    continue;
                }
                found = true;
                // 直接读 CTP 的 pStyle/@w:val，避免 POI 高层 getStyle() 对
                // 低层编辑过的 pPr 返回 null 的已知怪癖（合并后 pStyle 由
                // ElementCopier.applyTargetRealHeadingStyle 在低层写入）。
                String sid = (ctp.getPPr().isSetPStyle())
                        ? ctp.getPPr().getPStyle().getVal() : null;
                assertEquals("4", sid,
                    "插入标题 '海易办移动端升级' 应采用目标 heading2 样式(id=4)，实际 pStyle=" + sid);
                // outlineLvl 应为 1（heading2）
                long ol = ctp.getPPr().getOutlineLvl().getVal().longValue();
                assertEquals(1, ol, "插入标题 outlineLvl 应为 1（heading2），实际 " + ol);
            }
            assertTrue(found, "应在合并文档中找到 '海易办移动端升级' 段落");
        }

        // ---- 断言 3：顶层章节数不应异常膨胀（目标原 3 章：1/2/3，插入是 1.2 子节，顶层仍为 3）----
        int topLevel = 0;
        for (SectionNode child : root.getChildren()) {
            if (child.getHeadingLevel() == 1) topLevel++;
        }
        assertEquals(3, topLevel, "合并后顶层章节数应为 3（1/2/3），实际 " + topLevel);
    }
}
