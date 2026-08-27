package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.junit.jupiter.api.*;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * DOCX章节合并功能测试 - 覆盖CHILD/SIBLING模式、目录编号、内容插入
 */
public class MergeFunctionTest {

    @TempDir
    Path tempDir;

    // ============ 辅助方法 ============

    /**
     * 创建带有数字编号标题的测试文档
     * 标题格式如 "1. 第一章"(Heading1), "1.1. 第一节"(Heading2) 等
     */
    private Path createTestDoc(String filename, List<HeadingContent> contents) throws Exception {
        Path path = tempDir.resolve(filename);
        try (XWPFDocument doc = new XWPFDocument()) {
            for (HeadingContent hc : contents) {
                XWPFParagraph p = doc.createParagraph();
                XWPFRun run = p.createRun();
                run.setText(hc.title);

                // 根据标题编号层级设置 Heading 样式
                int headingLevel = computeHeadingLevel(hc.title);
                p.setStyle("Heading" + headingLevel);

                // 设置 outlineLvl（Word 目录依赖此属性）
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
                if (!ctp.isSetPPr()) {
                    ctp.addNewPPr();
                }
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber outlineLvl;
                if (pPr.isSetOutlineLvl()) {
                    outlineLvl = pPr.getOutlineLvl();
                } else {
                    outlineLvl = pPr.addNewOutlineLvl();
                }
                outlineLvl.setVal(java.math.BigInteger.valueOf(headingLevel - 1));

                // 添加正文内容（如果有）
                if (hc.bodyText != null && !hc.bodyText.isEmpty()) {
                    XWPFParagraph bodyP = doc.createParagraph();
                    XWPFRun bodyRun = bodyP.createRun();
                    bodyRun.setText(hc.bodyText);
                }
            }
            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
        return path;
    }

    /**
     * 根据标题文本计算 Heading 级别
     * 格式: "1. " -> 1, "1.1. " -> 2, "1.1.1. " -> 3
     */
    private int computeHeadingLevel(String title) {
        java.util.regex.Matcher matcher = java.util.regex.Pattern
            .compile("^(\\d+(?:\\.\\d+)*)\\.\\s+")
            .matcher(title.trim());
        if (matcher.find()) {
            String numberPart = matcher.group(1);
            return numberPart.split("\\.").length;
        }
        return 1; // 默认 Heading1
    }

    /**
     * 辅助类：标题+正文
     */
    static class HeadingContent {
        final String title;
        final String bodyText;

        HeadingContent(String title, String bodyText) {
            this.title = title;
            this.bodyText = bodyText;
        }

        HeadingContent(String title) {
            this(title, null);
        }
    }

    /**
     * 获取文档中所有段落的文本（用于验证内容）
     */
    private List<String> getAllParagraphTexts(XWPFDocument doc) {
        List<String> texts = new ArrayList<>();
        for (var para : doc.getParagraphs()) {
            String text = para.getText().trim();
            if (!text.isEmpty()) {
                texts.add(text);
            }
        }
        return texts;
    }

    /**
     * 打印章节树结构
     */
    private void printTree(SectionNode root) {
        System.out.println(root.toTreeString(0));
    }

    /**
     * 递归收集章节树中所有节点的章节编号
     */
    private void collectSectionNumbers(SectionNode node, List<String> numbers) {
        if (node.getHeadingLevel() > 0) {
            numbers.add(node.getSectionNumber());
        }
        for (SectionNode child : node.getChildren()) {
            collectSectionNumbers(child, numbers);
        }
    }

    // ============ 测试用例1: CHILD模式 - 基本场景 ============
    /**
     * 场景: A.docx 1.1 目录插入到 B.docx 2 目录下(CHILD模式)
     * 预期: A的1.1变为B的2.1，原B的2.1后延为2.2
     */
    @Test
    @DisplayName("CHILD模式: 源1.1插入目标2下 -> 变为2.1, 原2.1后延为2.2")
    public void testChildMode_Basic() throws Exception {
        // 创建源文档A
        Path sourcePath = createTestDoc("sourceA.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 第一节", "第一节正文"),
            new HeadingContent("1.2. 第二节", "第二节正文"),
            new HeadingContent("2. 第二章", "第二章正文")
        ));

        // 创建目标文档B
        Path targetPath = createTestDoc("targetB.docx", List.of(
            new HeadingContent("1. 目标第一章", "目标第一章正文"),
            new HeadingContent("2. 目标第二章", "目标第二章正文"),
            new HeadingContent("2.1. 目标第一节", "目标第一节正文"),
            new HeadingContent("2.2. 目标第二节", "目标第二节正文"),
            new HeadingContent("3. 目标第三章", "目标第三章正文")
        ));

        // 验证源文档章节结构
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("===== 源文档A章节结构 =====");
            printTree(root);
            assertNotNull(root.findByNumber("1.1"), "源文档应包含1.1章节");
            assertNotNull(root.findByNumber("1.2"), "源文档应包含1.2章节");
        }

        // 验证目标文档章节结构
        try (FileInputStream fis = new FileInputStream(targetPath.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("===== 目标文档B章节结构 =====");
            printTree(root);
            assertNotNull(root.findByNumber("2.1"), "目标文档应包含2.1章节");
            assertNotNull(root.findByNumber("2.2"), "目标文档应包含2.2章节");
            assertNotNull(root.findByNumber("3"), "目标文档应包含3章节");
        }

        // 执行合并: A的1.1 -> B的2 (CHILD模式)
        Path outputPath = tempDir.resolve("merged_child.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(CHILD模式) =====");
            printTree(mergedRoot);

            // 验证目录结构
            // 预期: 1(目标第一章), 2(目标第二章), 2.1(第一节-来自A,作为第一个子章节), 2.2(目标第一节-原2.1后延), 2.3(目标第二节-原2.2后延), 3(目标第三章)
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1章节");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2章节");
            assertNotNull(mergedRoot.findByNumber("2.3"), "应包含2.3章节");
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节");

            // 验证A的1.1内容作为2.1插入（第一个子章节，原B子章节整体后延）
            SectionNode node2_1 = mergedRoot.findByNumber("2.1");
            assertTrue(node2_1.getHeadingText().contains("第一节"),
                "2.1标题应包含'第一节'（来自A），实际为: " + node2_1.getHeadingText());

            // 验证原B的2.1后延为2.2
            SectionNode node2_2 = mergedRoot.findByNumber("2.2");
            assertTrue(node2_2.getHeadingText().contains("目标第一节"),
                "2.2标题应包含'目标第一节'（原2.1后延），实际为: " + node2_2.getHeadingText());

            // 验证原B的2.2后延为2.3
            SectionNode node2_3 = mergedRoot.findByNumber("2.3");
            assertTrue(node2_3.getHeadingText().contains("目标第二节"),
                "2.3标题应包含'目标第二节'（原2.2后延），实际为: " + node2_3.getHeadingText());

            // 验证3没有被影响
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertTrue(node3.getHeadingText().contains("目标第三章"),
                "3标题应包含'目标第三章'");

            // 验证正文内容也被插入
            List<String> texts = getAllParagraphTexts(mergedDoc);
            System.out.println("===== 合并后文档段落文本 =====");
            for (String t : texts) {
                System.out.println("  - " + t);
            }

            // ★ 关键验证：正文归属于正确的章节（不是只检查"文档中存在"）
            String body2_1 = extractBodyText(mergedRoot, "2.1");
            assertTrue(body2_1.contains("第一节正文"),
                "2.1(来自A)的正文应包含'第一节正文'，实际: " + body2_1);
            // 同时验证后延章节的正文跟随其编号迁移，未被污染
            String body2_2 = extractBodyText(mergedRoot, "2.2");
            assertTrue(body2_2.contains("目标第一节正文"),
                "2.2(原2.1后延)的正文应包含'目标第一节正文'，实际: " + body2_2);
            String body2_3 = extractBodyText(mergedRoot, "2.3");
            assertTrue(body2_3.contains("目标第二节正文"),
                "2.3(原2.2后延)的正文应包含'目标第二节正文'，实际: " + body2_3);
        }
    }

    /** 提取指定编号节点的直接正文文本 */
    private String extractBodyText(SectionNode root, String number) {
        SectionNode node = root.findByNumber(number);
        if (node == null) return "[节点不存在]";
        StringBuilder sb = new StringBuilder();
        for (var e : node.getDirectBodyElements()) {
            if (e instanceof XWPFParagraph) {
                String t = ((XWPFParagraph) e).getText().trim();
                if (!t.isEmpty()) { if (sb.length() > 0) sb.append("\n"); sb.append(t); }
            }
        }
        return sb.toString();
    }

    // ============ 测试用例2: SIBLING模式 - 基本场景 ============
    /**
     * 场景: A.docx 1.1 目录插入到 B.docx 2 目录后(SIBLING模式)
     * 预期: A的1.1变为B的3，原B的3后延为4
     */

    // ============ 测试用例3: CHILD模式 - 深层目录 ============
    /**
     * 场景: A.docx 1.1.1 目录插入到 B.docx 2.1 目录下(CHILD模式)
     * 预期: A的1.1.1变为B的2.1.1，原B的2.1.1后延为2.1.2
     */
    @Test
    @DisplayName("CHILD模式-深层: 源1.1.1插入目标2.1下 -> 变为2.1.1, 原2.1.1后延为2.1.2")
    public void testChildMode_Deep() throws Exception {
        // 创建源文档A (含三级目录)
        Path sourcePath = createTestDoc("sourceA_deep.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 第一节", "第一节正文"),
            new HeadingContent("1.1.1. 第一小节", "第一小节正文"),
            new HeadingContent("1.1.2. 第二小节", "第二小节正文"),
            new HeadingContent("1.2. 第二节", "第二节正文")
        ));

        // 创建目标文档B (含三级目录)
        Path targetPath = createTestDoc("targetB_deep.docx", List.of(
            new HeadingContent("1. 目标第一章", "目标第一章正文"),
            new HeadingContent("2. 目标第二章", "目标第二章正文"),
            new HeadingContent("2.1. 目标第一节", "目标第一节正文"),
            new HeadingContent("2.1.1. 目标第一小节", "目标第一小节正文"),
            new HeadingContent("2.1.2. 目标第二小节", "目标第二小节正文"),
            new HeadingContent("2.2. 目标第二节", "目标第二节正文"),
            new HeadingContent("3. 目标第三章", "目标第三章正文")
        ));

        // 执行合并: A的1.1.1 -> B的2.1 (CHILD模式)
        Path outputPath = tempDir.resolve("merged_child_deep.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1.1", "2.1", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(CHILD深层) =====");
            printTree(mergedRoot);

            // 验证目录结构
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1章节");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2章节");
            assertNotNull(mergedRoot.findByNumber("2.1.3"), "应包含2.1.3章节");

            // 验证A的1.1.1内容作为2.1.1插入（第一个子章节，原B子章节整体后延）
            SectionNode node2_1_1 = mergedRoot.findByNumber("2.1.1");
            assertTrue(node2_1_1.getHeadingText().contains("第一小节"),
                "2.1.1标题应包含'第一小节'（来自A），实际为: " + node2_1_1.getHeadingText());

            // 验证原B的2.1.1后延为2.1.2
            SectionNode node2_1_2 = mergedRoot.findByNumber("2.1.2");
            assertTrue(node2_1_2.getHeadingText().contains("目标第一小节"),
                "2.1.2标题应包含'目标第一小节'（原2.1.1后延），实际为: " + node2_1_2.getHeadingText());

            // 验证原B的2.1.2后延为2.1.3
            SectionNode node2_1_3 = mergedRoot.findByNumber("2.1.3");
            assertTrue(node2_1_3.getHeadingText().contains("目标第二小节"),
                "2.1.3标题应包含'目标第二小节'（原2.1.2后延），实际为: " + node2_1_3.getHeadingText());

            // ★ 正文归属验证
            String body2_1_1 = extractBodyText(mergedRoot, "2.1.1");
            assertTrue(body2_1_1.contains("第一小节正文"),
                "2.1.1(来自A)正文应包含'第一小节正文'，实际: " + body2_1_1);
            String body2_1_2 = extractBodyText(mergedRoot, "2.1.2");
            assertTrue(body2_1_2.contains("目标第一小节正文"),
                "2.1.2(原2.1.1后延)正文应包含'目标第一小节正文'，实际: " + body2_1_2);
        }
    }

    // ============ 测试用例4: SIBLING模式 - 深层目录 ============
    /**
     * 场景: A.docx 1.1.1 目录插入到 B.docx 2.1 目录后(SIBLING模式)
     * 预期: A的1.1.1变为B的2.2，原B的2.2后延为2.3
     */

    // ============ 测试用例5: 连续多级编号验证 ============
    /**
     * 验证插入后整个文档的目录编号保持连续
     */
    @Test
    @DisplayName("目录编号连续性验证: 多级目录合并后编号连续正确")
    public void testNumberingContinuity() throws Exception {
        // 创建源文档
        Path sourcePath = createTestDoc("sourceA_continuity.docx", List.of(
            new HeadingContent("1. A第一章", "A第一章正文"),
            new HeadingContent("1.1. A第一节", "A第一节正文")
        ));

        // 创建目标文档
        Path targetPath = createTestDoc("targetB_continuity.docx", List.of(
            new HeadingContent("1. B第一章", "B第一章正文"),
            new HeadingContent("2. B第二章", "B第二章正文"),
            new HeadingContent("2.1. B第一节", "B第一节正文"),
            new HeadingContent("2.2. B第二节", "B第二节正文"),
            new HeadingContent("3. B第三章", "B第三章正文")
        ));

        // 执行合并: A的1.1 -> B的2 (CHILD模式)
        Path outputPath = tempDir.resolve("merged_continuity.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(连续性验证) =====");
            printTree(mergedRoot);

            // 收集所有章节编号
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            System.out.println("章节编号列表: " + numbers);

            // 验证所有期望的编号都存在
            assertTrue(numbers.contains("1"), "应包含1");
            assertTrue(numbers.contains("2"), "应包含2");
            assertTrue(numbers.contains("2.1"), "应包含2.1 (来自A的1.1)");
            assertTrue(numbers.contains("2.2"), "应包含2.2 (原B的2.1)");
            assertTrue(numbers.contains("2.3"), "应包含2.3 (原B的2.2)");
            assertTrue(numbers.contains("3"), "应包含3");

            // 验证没有重复编号
            for (int i = 0; i < numbers.size(); i++) {
                for (int j = i + 1; j < numbers.size(); j++) {
                    assertNotEquals(numbers.get(i), numbers.get(j),
                        "不应存在重复章节编号: " + numbers.get(i));
                }
            }
        }
    }

    // ============ 测试用例6: 内容完整性验证 ============
    /**
     * 验证合并后源章节的所有内容（标题+正文）都正确插入
     */
    @Test
    @DisplayName("内容完整性验证: 源章节的所有内容被正确插入目标文档")
    public void testContentCompleteness() throws Exception {
        // 创建源文档A：包含标题、正文和子章节
        Path sourcePath = createTestDoc("sourceA_content.docx", List.of(
            new HeadingContent("1. 源章节", "源章节介绍"),
            new HeadingContent("1.1. 子章节A", "子章节A内容"),
            new HeadingContent("1.2. 子章节B", "子章节B内容")
        ));

        // 创建目标文档B
        Path targetPath = createTestDoc("targetB_content.docx", List.of(
            new HeadingContent("1. 目标章节", "目标章节介绍")
        ));

        // 执行合并: A的1 -> B的1 (CHILD模式，将源1作为目标1的子章节插入)
        Path outputPath = tempDir.resolve("merged_content.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        // 将源1.1（子章节A）插入到目标1下
        MergeRule rule = new MergeRule(sourcePath, "1.1", "1", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            List<String> texts = getAllParagraphTexts(mergedDoc);
            System.out.println("===== 合并后文档段落文本(内容完整性) =====");
            for (String t : texts) {
                System.out.println("  - " + t);
            }

            // 验证目标文档的原始内容仍在
            assertTrue(texts.stream().anyMatch(t -> t.contains("目标章节")),
                "应包含目标章节的标题");
            assertTrue(texts.stream().anyMatch(t -> t.contains("目标章节介绍")),
                "应包含目标章节的正文");

            // 验证源文档的内容被插入
            assertTrue(texts.stream().anyMatch(t -> t.contains("子章节A")),
                "应包含源章节的标题'子章节A'");
            assertTrue(texts.stream().anyMatch(t -> t.contains("子章节A内容")),
                "应包含源章节的正文'子章节A内容'");
        }
    }

    // ============ 测试用例7: 多级目录连续插入 ============
    /**
     * 场景：先CHILD插入再SIBLING插入，验证多次合并后编号正确
     */
    @Test
    @DisplayName("多次合并: CHILD+SIBLING混合模式插入")
    public void testMultipleMerges() throws Exception {
        // 创建源文档A
        Path sourcePath = createTestDoc("sourceA_multi.docx", List.of(
            new HeadingContent("1. A第一章", "A第一章正文"),
            new HeadingContent("1.1. A第一节", "A第一节正文")
        ));

        // 创建目标文档B
        Path targetPath = createTestDoc("targetB_multi.docx", List.of(
            new HeadingContent("1. B第一章", "B第一章正文"),
            new HeadingContent("2. B第二章", "B第二章正文"),
            new HeadingContent("3. B第三章", "B第三章正文")
        ));

        // 执行两次合并
        Path outputPath = tempDir.resolve("merged_multi.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        // 第一次: A的1.1 -> B的1 (CHILD)
        plan.addRule(new MergeRule(sourcePath, "1.1", "1", MergeRule.InsertMode.CHILD));
        // 第二次: A的1 -> B的2 (SIBLING)
        plan.addRule(new MergeRule(sourcePath, "1", "2", MergeRule.InsertMode.SIBLING));

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(多次合并) =====");
            printTree(mergedRoot);

            // 收集所有章节编号
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            System.out.println("章节编号列表: " + numbers);

            // 验证所有期望的编号都存在（顺序不重要）
            assertTrue(numbers.contains("1"), "应包含1");
            assertTrue(numbers.contains("1.1"), "应包含1.1 (A的1.1作为CHILD插入)");
            assertTrue(numbers.contains("2"), "应包含2");
            assertTrue(numbers.contains("3"), "应包含3");
            assertTrue(numbers.contains("4"), "应包含4 (A的1作为SIBLING插入)");

            // 验证没有重复编号
            for (int i = 0; i < numbers.size(); i++) {
                for (int j = i + 1; j < numbers.size(); j++) {
                    assertNotEquals(numbers.get(i), numbers.get(j),
                        "不应存在重复章节编号: " + numbers.get(i));
                }
            }
        }
    }

    // ============ 用例5: CHILD模式——插入到空父节点 ============
    /**
     * 场景: A.docx 1.1 目录插入到 B.docx 3 下(CHILD模式)，3下无子节点
     * 预期: A的1.1变为B的3.1
     */
    @Test
    @DisplayName("用例5-CHILD空父节点: 源1.1插入无子节点的目标3下 -> 变为3.1")
    public void testChildMode_EmptyParent() throws Exception {
        // 创建源文档A
        Path sourcePath = createTestDoc("sourceA_empty.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 概述", "概述正文"),
            new HeadingContent("1.2. 第二节", "第二节正文")
        ));

        // 创建目标文档B（"3"下无子节点）
        Path targetPath = createTestDoc("targetB_empty.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("2. 第二章", "第二章正文"),
            new HeadingContent("3. 第三章", "第三章正文")
        ));

        // 执行合并: A的1.1 -> B的3 (CHILD模式)
        Path outputPath = tempDir.resolve("merged_empty_parent.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(空父节点CHILD) =====");
            printTree(mergedRoot);

            // 验证目录结构
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节");
            assertNotNull(mergedRoot.findByNumber("3.1"), "应包含3.1章节");

            // 验证3.1标题包含"概述"
            SectionNode node3_1 = mergedRoot.findByNumber("3.1");
            assertTrue(node3_1.getHeadingText().contains("概述"),
                "3.1标题应包含'概述'，实际为: " + node3_1.getHeadingText());

            // 验证3的子节点只有1个
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertEquals(1, node3.getChildren().size(), "3应只有1个子节点");

            // 验证正文内容也被插入
            List<String> texts = getAllParagraphTexts(mergedDoc);
            boolean hasSourceBody = texts.stream().anyMatch(t -> t.contains("概述正文"));
            assertTrue(hasSourceBody, "合并后的文档应包含来自A的正文内容'概述正文'");
        }
    }

    // ============ 测试用例2: SIBLING模式 - 基本场景 ============
    /**
     * 场景: A.docx 1.1 目录插入到 B.docx 2 目录后(SIBLING模式)
     * 预期: A的1.1变为B的3，原B的3后延为4
     */
    @Test
    @DisplayName("SIBLING模式: 源1.1插入目标2同级 -> 变为3, 原3后延为4")
    public void testSiblingMode_Basic() throws Exception {
        // 创建源文档A
        Path sourcePath = createTestDoc("sourceA_sib.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 第一节", "第一节正文"),
            new HeadingContent("1.2. 第二节", "第二节正文"),
            new HeadingContent("2. 第二章", "第二章正文")
        ));

        // 创建目标文档B
        Path targetPath = createTestDoc("targetB_sib.docx", List.of(
            new HeadingContent("1. 目标第一章", "目标第一章正文"),
            new HeadingContent("2. 目标第二章", "目标第二章正文"),
            new HeadingContent("2.1. 目标第一节", "目标第一节正文"),
            new HeadingContent("2.2. 目标第二节", "目标第二节正文"),
            new HeadingContent("3. 目标第三章", "目标第三章正文")
        ));

        // 执行合并: A的1.1 -> B的2 (SIBLING模式)
        Path outputPath = tempDir.resolve("merged_sibling_basic.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.SIBLING);
        plan.addRule(rule);
        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(SIBLING模式) =====");
            printTree(mergedRoot);

            // 预期: 1, 2, 2.1, 2.2, 3(来自A的1.1), 4(原B的3后延)
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1章节");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2章节");
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节(来自A的1.1)");
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4章节(原B的3后延)");

            // 验证A的1.1作为3插入（与2同级）
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertTrue(node3.getHeadingText().contains("第一节"),
                "3标题应包含'第一节'（来自A），实际为: " + node3.getHeadingText());

            // 验证原B的3后延为4
            SectionNode node4 = mergedRoot.findByNumber("4");
            assertTrue(node4.getHeadingText().contains("目标第三章"),
                "4标题应包含'目标第三章'（原3后延），实际为: " + node4.getHeadingText());

            // 正文归属验证
            String body3 = extractBodyText(mergedRoot, "3");
            assertTrue(body3.contains("第一节正文"),
                "3(来自A)的正文应包含'第一节正文'，实际: " + body3);
            String body4 = extractBodyText(mergedRoot, "4");
            assertTrue(body4.contains("目标第三章正文"),
                "4(原3后延)的正文应包含'目标第三章正文'，实际: " + body4);

            // 编号无重复
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            assertEquals(numbers.size(), new java.util.HashSet<>(numbers).size(), "不应存在重复编号");
        }
    }

    // ============ 测试用例4: SIBLING模式 - 深层目录 ============
    /**
     * 场景: A.docx 1.1.1 目录插入到 B.docx 2.1 目录后(SIBLING模式)
     * 预期: A的1.1.1变为B的2.2，原B的2.2后延为2.3
     */
    @Test
    @DisplayName("SIBLING模式-深层: 源1.1.1插入目标2.1同级 -> 变为2.2, 原2.2后延为2.3")
    public void testSiblingMode_Deep() throws Exception {
        // 创建源文档A (含三级目录)
        Path sourcePath = createTestDoc("sourceA_sib_deep.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 第一节", "第一节正文"),
            new HeadingContent("1.1.1. 第一小节", "第一小节正文"),
            new HeadingContent("1.1.2. 第二小节", "第二小节正文"),
            new HeadingContent("1.2. 第二节", "第二节正文")
        ));

        // 创建目标文档B (含三级目录)
        Path targetPath = createTestDoc("targetB_sib_deep.docx", List.of(
            new HeadingContent("1. 目标第一章", "目标第一章正文"),
            new HeadingContent("2. 目标第二章", "目标第二章正文"),
            new HeadingContent("2.1. 目标第一节", "目标第一节正文"),
            new HeadingContent("2.1.1. 目标第一小节", "目标第一小节正文"),
            new HeadingContent("2.1.2. 目标第二小节", "目标第二小节正文"),
            new HeadingContent("2.2. 目标第二节", "目标第二节正文"),
            new HeadingContent("3. 目标第三章", "目标第三章正文")
        ));

        // 执行合并: A的1.1.1 -> B的2.1 (SIBLING模式)
        Path outputPath = tempDir.resolve("merged_sibling_deep.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1.1", "2.1", MergeRule.InsertMode.SIBLING);
        plan.addRule(rule);
        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(SIBLING深层) =====");
            printTree(mergedRoot);

            // 预期: 2.1(目标第一节), 2.1.1, 2.1.2(未受影响), 2.2(来自A的1.1.1), 2.3(原B的2.2后延)
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1章节");
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1章节");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2章节");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2章节(来自A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("2.3"), "应包含2.3章节(原B的2.2后延)");

            // 验证A的1.1.1作为2.2插入（与2.1同级）
            SectionNode node2_2 = mergedRoot.findByNumber("2.2");
            assertTrue(node2_2.getHeadingText().contains("第一小节"),
                "2.2标题应包含'第一小节'（来自A），实际为: " + node2_2.getHeadingText());

            // 验证原B的2.2后延为2.3
            SectionNode node2_3 = mergedRoot.findByNumber("2.3");
            assertTrue(node2_3.getHeadingText().contains("目标第二节"),
                "2.3标题应包含'目标第二节'（原2.2后延），实际为: " + node2_3.getHeadingText());

            // 正文归属验证
            String body2_2 = extractBodyText(mergedRoot, "2.2");
            assertTrue(body2_2.contains("第一小节正文"),
                "2.2(来自A)的正文应包含'第一小节正文'，实际: " + body2_2);
            String body2_3 = extractBodyText(mergedRoot, "2.3");
            assertTrue(body2_3.contains("目标第二节正文"),
                "2.3(原2.2后延)的正文应包含'目标第二节正文'，实际: " + body2_3);

            // 编号无重复
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            assertEquals(numbers.size(), new java.util.HashSet<>(numbers).size(), "不应存在重复编号");
        }
    }

    // ============ 用例6: SIBLING模式——插入到末尾 ============
    /**
     * 场景: A.docx 1.1 目录插入到 B.docx 最后一个顶级节点后(SIBLING模式)
     * 预期: A的1.1变为B的最后一个顶级节点(新增顶级章节)
     */
    @Test
    @DisplayName("SIBLING模式-末尾: 源1.1插入目标最后一个顶级节点后 -> 新增顶级章节")
    public void testSiblingMode_InsertAtEnd() throws Exception {
        // 创建源文档A
        Path sourcePath = createTestDoc("sourceA_sib_end.docx", List.of(
            new HeadingContent("1. 第一章", "第一章正文"),
            new HeadingContent("1.1. 第一节", "第一节正文"),
            new HeadingContent("1.2. 第二节", "第二节正文")
        ));

        // 创建目标文档B（3个顶级章节）
        Path targetPath = createTestDoc("targetB_sib_end.docx", List.of(
            new HeadingContent("1. 目标第一章", "目标第一章正文"),
            new HeadingContent("2. 目标第二章", "目标第二章正文"),
            new HeadingContent("3. 目标第三章", "目标第三章正文")
        ));

        // 执行合并: A的1.1 -> B的3 (SIBLING模式，3是最后一个顶级节点)
        Path outputPath = tempDir.resolve("merged_sibling_end.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.SIBLING);
        plan.addRule(rule);
        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(SIBLING末尾) =====");
            printTree(mergedRoot);

            // 预期: 1, 2, 3(未受影响), 4(新增的顶级章节，来自A的1.1)
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节");
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4章节(新增的顶级章节)");

            // 验证A的1.1作为新的顶级章节4插入
            SectionNode node4 = mergedRoot.findByNumber("4");
            assertTrue(node4.getHeadingText().contains("第一节"),
                "4标题应包含'第一节'（来自A），实际为: " + node4.getHeadingText());

            // 验证原3未受影响
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertTrue(node3.getHeadingText().contains("目标第三章"),
                "3标题应包含'目标第三章'");

            // 正文归属验证
            String body4 = extractBodyText(mergedRoot, "4");
            assertTrue(body4.contains("第一节正文"),
                "4(来自A)的正文应包含'第一节正文'，实际: " + body4);

            // 编号无重复
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            assertEquals(numbers.size(), new java.util.HashSet<>(numbers).size(), "不应存在重复编号");
        }
    }
}
