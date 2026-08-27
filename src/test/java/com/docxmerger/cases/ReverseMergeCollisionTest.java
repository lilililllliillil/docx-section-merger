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
 * 复现“反向合并序号丢失”的精确根因：源(3.docx风格)与目标(2.docx风格)【标题样式 ID 冲突】。
 *
 * 3.docx 的标题样式 ID 为 {3,4,5,6}（层级 1-4 左右，带 numPr/段落级 outlineLvl）；
 * 2.docx 的标题样式 ID 同样含 {4,5,6}（但层级更深 4-6，且无 numPr）。
 * 合并时 StyleNumberingTransfer 因 ID 已存在而不再转移源样式，源标题段落的 pStyle 引用
 * 落到目标文档【同名但不同层级】的样式上，导致层级错乱、序号被重编号逻辑剥离。
 *
 * 本测试构造上述冲突，合并后检查插入标题的文本编号是否被保留。
 */
public class ReverseMergeCollisionTest {

    private static void addStyle(XWPFDocument doc, String id, String name, int outlineLevel0) {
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

    /** 目标：2.docx 风格 —— 样式 ID 4/5/6 用在【深层】(层级 4/5/6)，无 numPr */
    private Path buildTarget() throws Exception {
        Path p = TestOutput.doc("ReverseMergeCollisionTest", "target");
        try (XWPFDocument doc = new XWPFDocument()) {
            addStyle(doc, "1", "heading 1", 0);   // l1
            addStyle(doc, "21", "heading 2", 1);  // l2
            addStyle(doc, "4", "heading 4", 3);   // l4  (冲突 ID，深层)
            addStyle(doc, "5", "heading 5", 4);   // l5  (冲突 ID，深层)
            addStyle(doc, "6", "heading 6", 5);   // l6  (冲突 ID，深层)

            addHeading(doc, "1", "1 章一");
            addHeading(doc, "21", "1.1 节一");
            addHeading(doc, "4", "1.1.1 深子节A");   // 目标自身的深层标题
            addBody(doc, "深子节A正文");
            addHeading(doc, "1", "2 章二");
            addHeading(doc, "21", "2.1 节二");

            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    /** 源：3.docx 风格 —— 样式 ID 4/5/6 用在【浅层】(层级 2/3/4)，带 numPr(抽象编号) */
    private Path buildSource() throws Exception {
        Path p = TestOutput.doc("ReverseMergeCollisionTest", "source");
        try (XWPFDocument doc = new XWPFDocument()) {
            // 源用 4=level2, 5=level3, 6=level4，与目标的 4/5/6 同 ID 但不同层级
            addStyle(doc, "4", "heading 2", 1);   // l2  (冲突 ID)
            addStyle(doc, "5", "heading 3", 2);   // l3  (冲突 ID)
            addStyle(doc, "6", "heading 4", 3);   // l4  (冲突 ID)

            addHeading(doc, "4", "2 源第二章");
            addHeading(doc, "4", "2.1 项目建设目标");   // ★ 将被插入，应保留 "2.1"
            addBody(doc, "项目建设目标正文");
            addHeading(doc, "5", "2.1.1 子节一");
            addHeading(doc, "4", "3 源第三章");

            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    @Test
    void collisionStripsNumber() throws Exception {
        Path target = buildTarget();
        Path source = buildSource();
        Path merged = TestOutput.doc("ReverseMergeCollisionTest", "merged");

        // 把源 2.1 (l2) 作为同级插入到目标 1.1 (l2) 之后；levelDelta=0，先隔离“ID 冲突”本身。
        MergePlan plan = new MergePlan(target, merged);
        plan.addRule(new MergeRule(source, "2.1", "1.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (XWPFDocument d = new XWPFDocument(new FileInputStream(merged.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(d);
            System.out.println("===== 冲突合并输出 =====");
            System.out.println(root.toTreeString(0));

            int lost = 0;
            for (XWPFParagraph para : d.getParagraphs()) {
                String t = para.getText();
                if (t == null || t.trim().isEmpty()) continue;
                if (!com.docxmerger.parser.HeadingDetector.detectHeadingLevel(para).isPresent()) continue;
                boolean startsWithNumber = t.trim().matches("^\\d+(?:\\.\\d+)*.*");
                System.out.println("  标题: " + t.trim() + "  | 以编号开头=" + startsWithNumber
                        + " | pStyle=" + para.getStyle());
                if (!startsWithNumber) lost++;
            }
            System.out.println("丢失编号的标题数: " + lost);
            assertEquals(0, lost, "冲突合并后不应有标题丢失文本编号");
        }
    }
}
