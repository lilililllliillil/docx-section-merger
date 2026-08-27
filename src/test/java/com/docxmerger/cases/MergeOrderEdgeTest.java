package com.docxmerger.cases;
import com.docxmerger.util.TestOutput;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 边界测试：验证"前面的规则把元素插入到后面规则目标之前"时，
 * findInsertionPoint 是否使用了过时的 bodyElements 索引，导致插入位置错位。
 *
 * 规则1: A.2.1(H2) -> B.1 (CHILD)  —— 在文档靠前位置插入
 * 规则2: A.1.1(H2) -> B.3 (CHILD)  —— 在文档靠后位置插入
 *
 * 若 bodyElements 在规则1之后是过时的，规则2的插入点会被算小，
 * 导致 A.1.1 被错误地插入到 section 3 之前（例如混进 section 1/2 区域）。
 */
public class MergeOrderEdgeTest {

    @TempDir
    Path tempDir;

    private Path createSourceA() throws Exception {
        Path path = tempDir.resolve("A_edge.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            add(doc, "1. 第一章", "第一章正文", 1);
            add(doc, "1.1. 第一节", "第一节正文", 2);
            add(doc, "1.1.1. 第一小节", "第一小节正文", 3);
            add(doc, "2. 第二章", "第二章正文", 1);
            add(doc, "2.1. 第一节", "2.1第一节正文", 2);
            add(doc, "3. 第三章", "第三章正文", 1);
            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
        return path;
    }

    private Path createTargetB() throws Exception {
        Path path = tempDir.resolve("B_edge.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            add(doc, "1. 目标第一章", "目标第一章正文", 1);
            add(doc, "1.1. 目标第一节", "1.1正文", 2);
            add(doc, "2. 目标第二章", "目标第二章正文", 1);
            add(doc, "2.1. 目标第一节", "2.1正文", 2);
            add(doc, "3. 目标第三章", "目标第三章正文", 1);
            try (java.io.FileOutputStream fos = new java.io.FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
        return path;
    }

    private void add(XWPFDocument doc, String title, String body, int level) throws Exception {
        XWPFParagraph p = doc.createParagraph();
        p.createRun().setText(title);
        p.setStyle("Heading" + level);
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
        if (!ctp.isSetPPr()) ctp.addNewPPr();
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber ol =
                pPr.isSetOutlineLvl() ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
        ol.setVal(java.math.BigInteger.valueOf(level - 1));
        XWPFParagraph b = doc.createParagraph();
        b.createRun().setText(body);
    }

    @Test
    @DisplayName("EDGE - 规则1插入靠前, 规则2插入靠后, 验证位置无错位")
    public void testStaleBodyElements() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Path outputPath = TestOutput.doc("MergeOrderEdgeTest", "EDGE_merged");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "2.1", "1", MergeRule.InsertMode.CHILD));
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        // 合并前记录源文档正文，用于按正文内容验证（标题文本会被重编号改写，不能作为依据）
        List<String> srcA_2_1_body = bodyOf(sourcePath, "2.1");
        List<String> srcA_1_1_body = bodyOf(sourcePath, "1.1");
        List<String> srcA_1_1_1_body = bodyOf(sourcePath, "1.1.1");

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== EDGE 输出结构 =====");
            System.out.println(root.toTreeString(0));
            try (java.io.FileWriter w = new java.io.FileWriter(TestOutput.file("MergeOrderEdgeTest", "EDGE_tree.txt").toFile())) {
                w.write(root.toTreeString(0));
            }

            // 规则1: A.2.1 -> B.1 (CHILD, 末位追加) 应成为 1.2（1.1 保留给原 B 第一节）；
            //       用正文内容验证（标题文本已被重编号）
            SectionNode n1_1 = root.findByNumber("1.1");
            assertNotNull(n1_1, "1.1 应存在(原B的第一节)");
            assertEquals(List.of("1.1正文"), bodyOfNode(root, "1.1"),
                    "1.1 的正文应等于原B的1.1正文");
            SectionNode n1_2 = root.findByNumber("1.2");
            assertNotNull(n1_2, "1.2 应存在(A的2.1，末位追加)");
            assertEquals(srcA_2_1_body, bodyOfNode(root, "1.2"),
                    "1.2 的正文应等于 A的2.1 正文");

            // 规则2: A.1.1 -> B.3 (CHILD, 末位追加；B.3 无子节点故成为 3.1，位于文档靠后)
            SectionNode n3_1 = root.findByNumber("3.1");
            assertNotNull(n3_1, "3.1 应存在(A的1.1)");
            assertEquals(srcA_1_1_body, bodyOfNode(root, "3.1"),
                    "3.1 的正文应等于 A的1.1 正文");
            assertEquals(srcA_1_1_1_body, bodyOfNode(root, "3.1.1"),
                    "3.1.1 的正文应等于 A的1.1.1 正文");

            // 关键校验: 3.1 必须是 section 3 的子节点, 而不是混进 section 1/2 区域
            assertEquals("3", n3_1.getParent().getSectionNumber(),
                    "3.1 的父节点应为 3 (即它位于文档靠后的 section 3 下), 实际父节点: "
                            + (n3_1.getParent() != null ? n3_1.getParent().getSectionNumber() : "null"));
        }
    }

    /** 读取指定文件中某章节的直接正文文本 */
    private List<String> bodyOf(Path docPath, String num) throws Exception {
        try (FileInputStream fis = new FileInputStream(docPath.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(doc);
            return bodyOfNode(root, num);
        }
    }

    private List<String> bodyOfNode(SectionNode root, String num) {
        SectionNode node = root.findByNumber(num);
        List<String> texts = new ArrayList<>();
        if (node == null) return texts;
        for (var e : node.getDirectBodyElements()) {
            if (e instanceof XWPFParagraph) {
                String t = ((XWPFParagraph) e).getText().trim();
                if (!t.isEmpty()) texts.add(t);
            }
        }
        return texts;
    }
}
