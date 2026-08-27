package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.util.TestOutput;
import org.apache.poi.xwpf.usermodel.*;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

import java.io.FileInputStream;
import java.math.BigInteger;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 复现“反向合并”缺陷：把源章节合并进【2.docx 风格】目标后，章节序号（文本编号）全部丢失。
 *
 * 2.docx 的特征（与正常可用的 4.docx 风格目标的关键差异）：
 *  - 标题样式 styleId 为 {1,21,31,4,5,6,7}（非标准 "HeadingN"），样式名为 "heading N"，
 *    outlineLvl 定义在【样式级】（非段落级），且标题样式【不含 numPr】（不自动编号）。
 *  - 部分标题【编号与标题间无空格】：如 "3.1.1.1功能列表"、"3.1.1.2.1海易办移动端升级"。
 *
 * 本测试构造 2.docx 风格目标，合并一个源章节进去，检查输出中每个标题的文本编号是否保留。
 */
public class ReverseMergeNumberingTest {

    /** 添加“2.docx 风格”标题样式：样式级 outlineLvl，无 numPr，名称为 "heading N" */
    private static void addTwoLikeHeadingStyle(XWPFDocument doc, String id, int outlineLevel0) {
        XWPFStyles styles = doc.createStyles();
        CTStyle ct = CTStyle.Factory.newInstance();
        ct.setType(STStyleType.PARAGRAPH);
        ct.setStyleId(id);
        ct.addNewName().setVal("heading " + (outlineLevel0 + 1));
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

    /** 构造 2.docx 风格目标：标题样式无 numPr，层级靠样式级 outlineLvl；含无空格编号标题 */
    private Path buildTwoLikeTarget() throws Exception {
        Path p = TestOutput.doc("ReverseMergeNumberingTest", "two_like_target");
        try (XWPFDocument doc = new XWPFDocument()) {
            addTwoLikeHeadingStyle(doc, "1", 0);   // heading 1 -> level1
            addTwoLikeHeadingStyle(doc, "21", 1);  // heading 2 -> level2
            addTwoLikeHeadingStyle(doc, "31", 2);  // heading 3 -> level3
            addTwoLikeHeadingStyle(doc, "4", 3);   // heading 4 -> level4
            addTwoLikeHeadingStyle(doc, "5", 4);   // heading 5 -> level5

            addHeading(doc, "1", "1 引言");
            addHeading(doc, "21", "1.1 小节一");
            addHeading(doc, "31", "1.1.1 子节一");
            addHeading(doc, "4", "1.1.1.1功能列表");          // ★ 无空格编号
            addHeading(doc, "4", "1.1.1.2 .2智能客服");         // ★ 编号内部含空格
            addBody(doc, "小节一正文");
            addHeading(doc, "1", "2 建设目标");
            addHeading(doc, "21", "2.1 目标一");
            addBody(doc, "目标一正文");

            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    /** 构造源文档（4.docx 风格：标题样式带 numPr + 段落级 outlineLvl，文本含编号） */
    private Path buildSource() throws Exception {
        Path p = TestOutput.doc("ReverseMergeNumberingTest", "source");
        try (XWPFDocument doc = new XWPFDocument()) {
            addTwoLikeHeadingStyle(doc, "9", 0);  // 仅占位，源用标准 Heading 样式即可
            // 用标准 Heading 样式（POI 默认无 numPr，但带 outlineLvl）
            addHeading(doc, "Heading1", "3 源第三章");
            addHeading(doc, "Heading2", "3.1 项目背景");
            addBody(doc, "项目背景正文");
            addHeading(doc, "Heading2", "3.2 项目建设内容");
            addBody(doc, "项目建设内容正文");

            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    @Test
    void reverseMergeKeepsNumbers() throws Exception {
        Path target = buildTwoLikeTarget();
        Path source = buildSource();
        Path merged = TestOutput.doc("ReverseMergeNumberingTest", "merged");

        MergePlan plan = new MergePlan(target, merged);
        // 把源 3.1 项目背景 作为同级插入到目标 1.1 之后
        plan.addRule(new MergeRule(source, "3.1", "1.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        // 读取输出，打印每个标题的文本与是否以数字开头
        try (XWPFDocument d = new XWPFDocument(new FileInputStream(merged.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(d);
            System.out.println("===== 反向合并输出章节树 =====");
            System.out.println(root.toTreeString(0));

            // 断言：每个真实标题的文本仍以层级编号开头（序号未丢失）
            int lost = 0;
            for (XWPFParagraph para : d.getParagraphs()) {
                String t = para.getText();
                if (t == null || t.trim().isEmpty()) continue;
                boolean isHeading = com.docxmerger.parser.HeadingDetector
                        .detectHeadingLevel(para).isPresent();
                if (!isHeading) continue;
                boolean startsWithNumber = t.trim().matches("^\\d+(?:\\.\\d+)*.*");
                System.out.println("  标题: " + t.trim() + "  | 以编号开头=" + startsWithNumber);
                if (!startsWithNumber) lost++;
            }
            System.out.println("丢失编号的标题数: " + lost);
            assertEquals(0, lost, "反向合并后不应有标题丢失文本编号");
        }
    }
}
