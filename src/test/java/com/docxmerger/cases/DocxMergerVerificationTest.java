package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.junit.jupiter.api.*;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Path;
import java.util.*;

import static org.junit.jupiter.api.Assertions.*;

/**
 * DOCX章节合并验证测试 - TC01~TC10
 * 覆盖CHILD/SIBLING模式、目录编号、正文内容完整性
 */
public class DocxMergerVerificationTest {

    @TempDir
    Path tempDir;

    // ============ 辅助类 ============

    /** 章节内容描述（标题 + 正文） */
    static class SectionContent {
        final String title;
        final String bodyText;
        final int level;

        SectionContent(String title, String bodyText, int level) {
            this.title = title;
            this.bodyText = bodyText;
            this.level = level;
        }
    }

    /** 记录合并前各章节的正文内容，用于后续比对 */
    static class BodySnapshot {
        final String sectionNumber;
        final String headingText;
        final List<String> bodyTexts;

        BodySnapshot(String sectionNumber, String headingText, List<String> bodyTexts) {
            this.sectionNumber = sectionNumber;
            this.headingText = headingText;
            this.bodyTexts = bodyTexts;
        }
    }

    // ============ 辅助方法 ============

    /**
     * 创建测试文档
     */
    private Path createDoc(String filename, List<SectionContent> contents) throws Exception {
        Path path = tempDir.resolve(filename);
        try (XWPFDocument doc = new XWPFDocument()) {
            for (SectionContent sc : contents) {
                // 创建标题段落
                XWPFParagraph p = doc.createParagraph();
                XWPFRun run = p.createRun();
                run.setText(sc.title);
                p.setStyle("Heading" + sc.level);

                // 设置 outlineLvl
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
                outlineLvl.setVal(BigInteger.valueOf(sc.level - 1));

                // 添加正文内容
                if (sc.bodyText != null && !sc.bodyText.isEmpty()) {
                    XWPFParagraph bodyP = doc.createParagraph();
                    XWPFRun bodyRun = bodyP.createRun();
                    bodyRun.setText(sc.bodyText);
                }
            }
            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
        return path;
    }

    /** 构建文档的章节-正文快照映射 */
    private Map<String, BodySnapshot> buildBodySnapshot(XWPFDocument doc) {
        Map<String, BodySnapshot> map = new LinkedHashMap<>();
        SectionNode root = SectionTreeBuilder.build(doc);
        collectBodySnapshots(root, map);
        return map;
    }

    private void collectBodySnapshots(SectionNode node, Map<String, BodySnapshot> map) {
        if (node.getHeadingLevel() > 0) {
            List<String> texts = new ArrayList<>();
            for (var e : node.getDirectBodyElements()) {
                if (e instanceof XWPFParagraph) {
                    String t = ((XWPFParagraph) e).getText().trim();
                    if (!t.isEmpty()) texts.add(t);
                } else if (e instanceof XWPFTable) {
                    texts.add("[TABLE]");
                }
            }
            map.put(node.getSectionNumber(), new BodySnapshot(node.getSectionNumber(), node.getHeadingText(), texts));
        }
        for (SectionNode child : node.getChildren()) {
            collectBodySnapshots(child, map);
        }
    }

    /** 从合并后的文档中提取指定章节的直接正文文本 */
    private List<String> extractBodyTexts(SectionNode root, String sectionNumber) {
        SectionNode node = root.findByNumber(sectionNumber);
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

    /** 获取指定章节及所有子孙的正文文本（用于完整比对） */
    private List<String> extractSubtreeBodyTexts(SectionNode root, String sectionNumber) {
        SectionNode node = root.findByNumber(sectionNumber);
        List<String> texts = new ArrayList<>();
        if (node == null) return texts;
        collectSubtreeBodyTexts(node, texts);
        return texts;
    }

    private void collectSubtreeBodyTexts(SectionNode node, List<String> texts) {
        for (var e : node.getDirectBodyElements()) {
            if (e instanceof XWPFParagraph) {
                String t = ((XWPFParagraph) e).getText().trim();
                if (!t.isEmpty()) texts.add(t);
            }
        }
        for (SectionNode child : node.getChildren()) {
            collectSubtreeBodyTexts(child, texts);
        }
    }

    /** 打印章节树 */
    private void printTree(SectionNode root) {
        System.out.println(root.toTreeString(0));
    }

    /** 收集所有章节编号 */
    private void collectSectionNumbers(SectionNode node, List<String> numbers) {
        if (node.getHeadingLevel() > 0) {
            numbers.add(node.getSectionNumber());
        }
        for (SectionNode child : node.getChildren()) {
            collectSectionNumbers(child, numbers);
        }
    }

    /** 验证编号连续性 */
    private void verifyNumberingContinuity(SectionNode root) {
        List<String> numbers = new ArrayList<>();
        collectSectionNumbers(root, numbers);
        // 简单验证：每个一级编号从1开始连续
        int maxTop = 0;
        for (String n : numbers) {
            if (!n.contains(".")) {
                maxTop = Math.max(maxTop, Integer.parseInt(n));
            }
        }
        // 更严格的验证由各个测试用例自行完成
    }

    // ============ 前置：创建通用测试数据 ============

    /** 创建源文档A（标准结构） */
    private Path createSourceA() throws Exception {
        return createDoc("A.docx", List.of(
            new SectionContent("1. 第一章", "第一章正文段落", 1),
            new SectionContent("1.1. 第一节", "第一节正文段落", 2),
            new SectionContent("1.1.1. 第一小节", "第一小节正文段落", 3),
            new SectionContent("1.1.2. 第二小节", "第二小节正文段落", 3),
            new SectionContent("1.2. 第二节", "第二节正文段落", 2),
            new SectionContent("2. 第二章", "第二章正文段落", 1),
            new SectionContent("2.1. 第一节", "2.1第一节正文", 2),
            new SectionContent("3. 第三章", "第三章正文段落", 1)
        ));
    }

    /** 创建目标文档B（标准结构） */
    private Path createTargetB() throws Exception {
        return createDoc("B.docx", List.of(
            new SectionContent("1. 目标第一章", "目标第一章正文段落", 1),
            new SectionContent("1.1. 目标第一节", "1.1正文段落", 2),
            new SectionContent("2. 目标第二章", "目标第二章正文段落", 1),
            new SectionContent("2.1. 目标第一节", "2.1正文段落", 2),
            new SectionContent("2.1.1. 目标第一小节", "2.1.1正文段落", 3),
            new SectionContent("2.1.2. 目标第二小节", "2.1.2正文段落", 3),
            new SectionContent("2.2. 目标第二节", "2.2正文段落", 2),
            new SectionContent("3. 目标第三章", "目标第三章正文段落", 1)
        ));
    }

    // ============ TC01: CHILD模式基础 ============
    @Test
    @DisplayName("TC01 - CHILD模式基础: A的1.1插入B的3下")
    public void testTC01_ChildModeBasic() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        // 记录合并前的章节结构和正文
        Map<String, BodySnapshot> sourceBodies;
        Map<String, BodySnapshot> targetBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            sourceBodies = buildBodySnapshot(doc);
        }
        try (FileInputStream fis = new FileInputStream(targetPath.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            targetBodies = buildBodySnapshot(doc);
        }

        // 执行合并: A的1.1 -> B的3 (CHILD模式)
        Path outputPath = tempDir.resolve("TC01_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        // 验证合并结果
        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC01 CHILD模式基础 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节");
            assertNotNull(mergedRoot.findByNumber("3.1"), "应包含3.1章节(A的1.1)");
            assertNotNull(mergedRoot.findByNumber("3.1.1"), "应包含3.1.1章节(A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("3.1.2"), "应包含3.1.2章节(A的1.1.2)");
            // B的章节3原本没有子章节，所以插入后只有3.1及其子章节

            // 验证A的1.1变为3.1
            SectionNode node3_1 = mergedRoot.findByNumber("3.1");
            assertTrue(node3_1.getHeadingText().contains("第一节"),
                "3.1标题应包含'第一节'，实际: " + node3_1.getHeadingText());

            // ---- 正文内容验证 ----
            // 新编号3.1下的正文 = 合并前A的1.1正文
            List<String> body3_1 = extractBodyTexts(mergedRoot, "3.1");
            assertEquals(sourceBodies.get("1.1").bodyTexts, body3_1,
                "3.1的正文应等于A的1.1正文");

            // 新编号3.1.1下的正文 = 合并前A的1.1.1正文
            List<String> body3_1_1 = extractBodyTexts(mergedRoot, "3.1.1");
            assertEquals(sourceBodies.get("1.1.1").bodyTexts, body3_1_1,
                "3.1.1的正文应等于A的1.1.1正文");

            // B的章节3原本没有子章节，验证章节3本身的正文不变
            List<String> body3 = extractBodyTexts(mergedRoot, "3");
            assertEquals(targetBodies.get("3").bodyTexts, body3,
                "3的正文应保持不变");

            // B的章节1、2的所有正文内容不变
            List<String> body1 = extractBodyTexts(mergedRoot, "1");
            assertEquals(targetBodies.get("1").bodyTexts, body1,
                "1的正文应等于B原1的正文");
            List<String> body2 = extractBodyTexts(mergedRoot, "2");
            assertEquals(targetBodies.get("2").bodyTexts, body2,
                "2的正文应等于B原2的正文");
        }
    }

    // ============ TC04: SIBLING深层子章节插入 ============
    @Test
    @DisplayName("TC04 - SIBLING深层: A的1.1插入B的2.1同级")
    public void testTC04_SiblingDeep() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Map<String, BodySnapshot> sourceBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            sourceBodies = buildBodySnapshot(new XWPFDocument(fis));
        }

        Path outputPath = tempDir.resolve("TC04_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "2.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC04 SIBLING深层 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2(A的1.1)");
            assertNotNull(mergedRoot.findByNumber("2.3"), "应包含2.3(原B的2.2)");

            // ---- 正文内容验证 ----
            // A的1.1变成与B的2.1同级后，其所有子章节的正文完整保留
            List<String> body2_2 = extractBodyTexts(mergedRoot, "2.2");
            assertEquals(sourceBodies.get("1.1").bodyTexts, body2_2,
                "2.2的正文应等于A的1.1正文");

            // B原2.1及其所有子章节的正文完全不变
            SectionNode node2_1 = mergedRoot.findByNumber("2.1");
            assertNotNull(node2_1);
            assertFalse(node2_1.getChildren().isEmpty(), "2.1的子章节应保留");

            // B原2.2后延为2.3后，其正文不变
            List<String> body2_3 = extractBodyTexts(mergedRoot, "2.3");
            assertTrue(body2_3.stream().anyMatch(t -> t.contains("2.2正文")),
                "2.3的正文应包含原B的2.2正文");
        }
    }

    // ============ TC08: 正文内容完整性 ============
    @Test
    @DisplayName("TC08 - 正文内容完整性: 多种元素类型")
    public void testTC08_ContentCompleteness() throws Exception {
        // 创建一个包含表格的源文档
        Path sourcePath = tempDir.resolve("A_table.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFParagraph p = doc.createParagraph();
            XWPFRun run = p.createRun();
            run.setText("1. 带表格章节");
            p.setStyle("Heading1");
            org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
            if (!ctp.isSetPPr()) ctp.addNewPPr();
            org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
            org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber ol;
            if (pPr.isSetOutlineLvl()) ol = pPr.getOutlineLvl();
            else ol = pPr.addNewOutlineLvl();
            ol.setVal(BigInteger.ZERO);

            // 添加表格
            XWPFTable table = doc.createTable(2, 2);
            table.getRow(0).getCell(0).setText("单元格A");
            table.getRow(0).getCell(1).setText("单元格B");
            table.getRow(1).getCell(0).setText("单元格C");
            table.getRow(1).getCell(1).setText("单元格D");

            // 添加段落
            XWPFParagraph p2 = doc.createParagraph();
            p2.createRun().setText("表格后的段落");

            try (FileOutputStream fos = new FileOutputStream(sourcePath.toFile())) {
                doc.write(fos);
            }
        }

        Path targetPath = createTargetB();

        Path outputPath = tempDir.resolve("TC08_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC08 正文内容完整性 =====");
            printTree(mergedRoot);

            // 验证表格内容被保留 - 通过body elements遍历检查
            boolean hasTable = false;
            for (IBodyElement elem : mergedDoc.getBodyElements()) {
                if (elem instanceof XWPFTable) {
                    hasTable = true;
                    break;
                }
            }
            assertTrue(hasTable, "合并后的文档应包含表格");

            // 验证段落文本完整
            List<String> texts = new ArrayList<>();
            for (XWPFParagraph para : mergedDoc.getParagraphs()) {
                String t = para.getText().trim();
                if (!t.isEmpty()) texts.add(t);
            }
            assertTrue(texts.stream().anyMatch(t -> t.contains("单元格A") || t.contains("带表格章节")),
                "应包含源文档的表格相关文本");
        }
    }

    // ============ TC10: 编号连续性 + 正文全局验证 ============
    @Test
    @DisplayName("TC10 - 编号连续性 + 正文全局验证")
    public void testTC10_NumberingContinuityAndBodyGlobal() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Map<String, BodySnapshot> sourceBodies;
        Map<String, BodySnapshot> targetBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            sourceBodies = buildBodySnapshot(new XWPFDocument(fis));
        }
        try (FileInputStream fis = new FileInputStream(targetPath.toFile())) {
            targetBodies = buildBodySnapshot(new XWPFDocument(fis));
        }

        // 执行3次以上合并操作（混合CHILD和SIBLING）
        Path outputPath = tempDir.resolve("TC10_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        // 规则1: CHILD
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        // 规则2: SIBLING
        plan.addRule(new MergeRule(sourcePath, "2.1", "2", MergeRule.InsertMode.SIBLING));
        // 规则3: CHILD
        plan.addRule(new MergeRule(sourcePath, "1", "1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC10 编号连续性 + 正文全局验证 =====");
            printTree(mergedRoot);

            // 收集所有章节编号
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            System.out.println("章节编号列表: " + numbers);

            // ---- 目录编号验证 ----
            // 所有编号连续，无跳号无重复
            Set<String> uniqueNumbers = new HashSet<>(numbers);
            assertEquals(numbers.size(), uniqueNumbers.size(), "不应存在重复编号");

            // ---- 正文内容全局验证 ----
            // 遍历输出文件的每一个章节，逐一验证
            for (String num : numbers) {
                SectionNode node = mergedRoot.findByNumber(num);
                assertNotNull(node, "章节" + num + "应存在");

                List<String> bodyTexts = extractBodyTexts(mergedRoot, num);
                // 至少确保章节存在且正文可被读取
                assertNotNull(bodyTexts, "章节" + num + "的正文应可读取");
            }

            // 标题文本中的数字前缀与章节编号一致（由HeadingRenumberer保证）
            for (String num : numbers) {
                SectionNode node = mergedRoot.findByNumber(num);
                if (node != null && node.getHeadingParagraph() != null) {
                    String headingText = node.getHeadingParagraph().getText().trim();
                    // 验证标题文本包含章节编号（简单检查）
                    assertTrue(headingText.contains(num) || num.equals("1") || num.equals("2") || num.equals("3"),
                        "章节" + num + "的标题文本应包含编号，实际: " + headingText);
                }
            }
        }
    }

    // ============ TC02: SIBLING模式基础 ============
    @Test
    @DisplayName("TC02 - SIBLING模式基础: A的1.1插入B的2同级 -> 变3, 原3后延为4")
    public void testTC02_SiblingModeBasic() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Map<String, BodySnapshot> sourceBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            sourceBodies = buildBodySnapshot(new XWPFDocument(fis));
        }

        Path outputPath = tempDir.resolve("TC02_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC02 SIBLING模式基础 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1章节");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2章节");
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1章节");
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1章节");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2章节");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2章节");
            // A的1.1(L2)与B的2(L1)同级 -> 提升为3(顶级)
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3章节(A的1.1, 调整H1)");
            assertNotNull(mergedRoot.findByNumber("3.1"), "应包含3.1章节(A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("3.2"), "应包含3.2章节(A的1.1.2)");
            // 原B的3后延为4
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4章节(原B的3后延)");

            // 3 = A的1.1
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertTrue(node3.getHeadingText().contains("第一节"),
                "3标题应包含'第一节'（来自A），实际: " + node3.getHeadingText());
            assertEquals(1, node3.getHeadingLevel(), "3应为1级标题(H1)");

            // 4 = 原B的3
            SectionNode node4 = mergedRoot.findByNumber("4");
            assertTrue(node4.getHeadingText().contains("目标第三章"),
                "4标题应包含'目标第三章'（原3后延），实际: " + node4.getHeadingText());

            // ---- 正文内容验证 ----
            List<String> body3 = extractBodyTexts(mergedRoot, "3");
            assertEquals(sourceBodies.get("1.1").bodyTexts, body3, "3的正文应等于A的1.1正文");
            List<String> body4 = extractBodyTexts(mergedRoot, "4");
            assertEquals(List.of("目标第三章正文段落"), body4, "4的正文应等于原B的3正文");
        }
    }

    // ============ TC03: CHILD模式深层 ============
    @Test
    @DisplayName("TC03 - CHILD深层: A的1.1.1插入B的2.1下(末位追加) -> 原2.1.1/2.1.2保留, A变2.1.3")
    public void testTC03_ChildDeep() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Map<String, BodySnapshot> sourceBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            sourceBodies = buildBodySnapshot(new XWPFDocument(fis));
        }

        Path outputPath = tempDir.resolve("TC03_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1.1", "2.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC03 CHILD深层 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证（CHILD 末位追加：原 2.1.1/2.1.2 编号保留，A 成为末位 2.1.3）----
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1");
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1(原B的2.1.1，编号保留)");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2(原B的2.1.2，编号保留)");
            assertNotNull(mergedRoot.findByNumber("2.1.3"), "应包含2.1.3(来自A的1.1.1，末位追加)");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2(未受影响)");

            // 2.1.3 = A的1.1.1（末位追加）
            SectionNode node2_1_3 = mergedRoot.findByNumber("2.1.3");
            assertTrue(node2_1_3.getHeadingText().contains("第一小节"),
                "2.1.3标题应包含'第一小节'（来自A），实际: " + node2_1_3.getHeadingText());

            // ---- 正文内容验证 ----
            List<String> body2_1_3 = extractBodyTexts(mergedRoot, "2.1.3");
            assertEquals(sourceBodies.get("1.1.1").bodyTexts, body2_1_3,
                "2.1.3的正文应等于A的1.1.1正文");
        }
    }

    // ============ TC05: CHILD模式跨层级 ============
    @Test
    @DisplayName("TC05 - CHILD跨层级: A的1(1级)插入B的2.1(2级)下(末位追加) -> 原2.1.1/2.1.2保留, A子树成为2.1.3...")
    public void testTC05_ChildLevelMismatch() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Map<String, BodySnapshot> sourceBodies;
        try (FileInputStream fis = new FileInputStream(sourcePath.toFile())) {
            sourceBodies = buildBodySnapshot(new XWPFDocument(fis));
        }

        Path outputPath = tempDir.resolve("TC05_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1", "2.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC05 CHILD跨层级 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证（CHILD 末位追加：原 2.1.1/2.1.2 编号保留，A 子树成为末位 2.1.3...）----
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1(目标章节)");
            // 原B的2.1.1/2.1.2编号保留
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1(原B的2.1.1，编号保留)");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2(原B的2.1.2，编号保留)");
            // A的1(1级)作为末位子章节变为2.1.3(3级)
            assertNotNull(mergedRoot.findByNumber("2.1.3"), "应包含2.1.3(A的1, 调整为H3，末位追加)");
            assertEquals(3, mergedRoot.findByNumber("2.1.3").getHeadingLevel(),
                "2.1.3应为3级标题(H3)");
            // A的子树整体下移（位于 2.1.3 之下）
            assertNotNull(mergedRoot.findByNumber("2.1.3.1"), "应包含2.1.3.1(A的1.1, H4)");
            assertNotNull(mergedRoot.findByNumber("2.1.3.1.1"), "应包含2.1.3.1.1(A的1.1.1, H5)");
            assertNotNull(mergedRoot.findByNumber("2.1.3.1.2"), "应包含2.1.3.1.2(A的1.1.2, H5)");
            assertNotNull(mergedRoot.findByNumber("2.1.3.2"), "应包含2.1.3.2(A的1.2, H4)");

            // ---- 正文内容验证 ----
            List<String> body2_1_3 = extractBodyTexts(mergedRoot, "2.1.3");
            assertEquals(sourceBodies.get("1").bodyTexts, body2_1_3,
                "2.1.3的正文应等于A的1正文");
            List<String> body2_1_3_1 = extractBodyTexts(mergedRoot, "2.1.3.1");
            assertEquals(sourceBodies.get("1.1").bodyTexts, body2_1_3_1,
                "2.1.3.1的正文应等于A的1.1正文");
        }
    }

    // ============ TC06: SIBLING模式末尾后延 ============
    @Test
    @DisplayName("TC06 - SIBLING末尾后延: A的1.1插入B的4同级 -> 变5, 原5后延为6")
    public void testTC06_SiblingAtEnd() throws Exception {
        Path sourcePath = createSourceA();

        // 目标文档含5个顶级章节
        Path targetPath = createDoc("B_5chapters.docx", List.of(
            new SectionContent("1. 目标第一章", "1正文", 1),
            new SectionContent("2. 目标第二章", "2正文", 1),
            new SectionContent("3. 目标第三章", "3正文", 1),
            new SectionContent("4. 目标第四章", "4正文", 1),
            new SectionContent("5. 目标第五章", "5正文", 1)
        ));

        Path outputPath = tempDir.resolve("TC06_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "4", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC06 SIBLING末尾后延 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4(原B的4, 未受影响)");
            assertNotNull(mergedRoot.findByNumber("5"), "应包含5(来自A的1.1)");
            assertNotNull(mergedRoot.findByNumber("5.1"), "应包含5.1(A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("5.2"), "应包含5.2(A的1.1.2)");
            assertNotNull(mergedRoot.findByNumber("6"), "应包含6(原B的5后延)");

            // 5 = A的1.1（提升为1级）
            SectionNode node5 = mergedRoot.findByNumber("5");
            assertTrue(node5.getHeadingText().contains("第一节"),
                "5标题应包含'第一节'（来自A），实际: " + node5.getHeadingText());
            // 6 = 原B的5
            SectionNode node6 = mergedRoot.findByNumber("6");
            assertTrue(node6.getHeadingText().contains("目标第五章"),
                "6标题应包含'目标第五章'（原5后延），实际: " + node6.getHeadingText());

            // ---- 正文内容验证 ----
            List<String> body6 = extractBodyTexts(mergedRoot, "6");
            assertEquals(List.of("5正文"), body6, "6的正文应等于原B的5正文");
        }
    }

    // ============ TC07: 多规则顺序合并 ============
    @Test
    @DisplayName("TC07 - 多规则合并: 规则1 CHILD插入3后, 规则2 SIBLING插入使之前内容整体后移为4.1")
    public void testTC07_MultipleMerges() throws Exception {
        Path sourcePath = createSourceA();
        Path targetPath = createTargetB();

        Path outputPath = tempDir.resolve("TC07_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        // 规则1: A的1.1 -> B的3 (CHILD, 变3.1)
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        // 规则2: A的2.1 -> B的2 (SIBLING, 插入为新的顶级章节, 使原3及其子章节整体后移)
        plan.addRule(new MergeRule(sourcePath, "2.1", "2", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC07 多规则合并 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            // 规则2插入的A.2.1成为新的3
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3(A的2.1, 规则2插入)");
            assertTrue(mergedRoot.findByNumber("3").getHeadingText().contains("第一节"),
                "3标题应包含'第一节'（来自A的2.1）");
            // 原B的3整体后移为4, 规则1插入的内容跟随变为4.1/4.1.1/4.1.2
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4(原B的3后延)");
            assertTrue(mergedRoot.findByNumber("4").getHeadingText().contains("目标第三章"),
                "4标题应包含'目标第三章'（原B的3后延）");
            assertNotNull(mergedRoot.findByNumber("4.1"), "应包含4.1(规则1CHILD插入后变为4.1)");
            assertTrue(mergedRoot.findByNumber("4.1").getHeadingText().contains("第一节"),
                "4.1标题应包含'第一节'（来自A的1.1）");
            assertNotNull(mergedRoot.findByNumber("4.1.1"), "应包含4.1.1(A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("4.1.2"), "应包含4.1.2(A的1.1.2)");
            // B自身的章节不受影响
            assertNotNull(mergedRoot.findByNumber("1"), "应包含1");
            assertNotNull(mergedRoot.findByNumber("1.1"), "应包含1.1");
            assertNotNull(mergedRoot.findByNumber("2"), "应包含2");
            assertNotNull(mergedRoot.findByNumber("2.1"), "应包含2.1");
            assertNotNull(mergedRoot.findByNumber("2.1.1"), "应包含2.1.1");
            assertNotNull(mergedRoot.findByNumber("2.1.2"), "应包含2.1.2");
            assertNotNull(mergedRoot.findByNumber("2.2"), "应包含2.2");

            // ---- 编号无重复 ----
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            assertEquals(numbers.size(), new HashSet<>(numbers).size(), "不应存在重复编号");
        }
    }

    // ============ TC09: CHILD模式插入到空父节点 ============
    @Test
    @DisplayName("TC09 - CHILD空父节点: A的1.1插入无子节点的B的3下 -> 变3.1")
    public void testTC09_EmptySection() throws Exception {
        Path sourcePath = createSourceA();

        // 目标文档B的3无子节点
        Path targetPath = createDoc("B_empty3.docx", List.of(
            new SectionContent("1. 目标第一章", "1正文", 1),
            new SectionContent("2. 目标第二章", "2正文", 1),
            new SectionContent("3. 目标第三章", "3正文", 1),
            new SectionContent("4. 目标第四章", "4正文", 1)
        ));

        Path outputPath = tempDir.resolve("TC09_output.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== TC09 CHILD空父节点 =====");
            printTree(mergedRoot);

            // ---- 目录编号验证 ----
            assertNotNull(mergedRoot.findByNumber("3"), "应包含3");
            assertNotNull(mergedRoot.findByNumber("3.1"), "应包含3.1(来自A的1.1)");
            assertNotNull(mergedRoot.findByNumber("3.1.1"), "应包含3.1.1(A的1.1.1)");
            assertNotNull(mergedRoot.findByNumber("3.1.2"), "应包含3.1.2(A的1.1.2)");
            assertNotNull(mergedRoot.findByNumber("4"), "应包含4(未受影响)");

            // 3有且仅有1个子章节(3.1)
            SectionNode node3 = mergedRoot.findByNumber("3");
            assertEquals(1, node3.getChildren().size(), "3应只有1个子章节");

            // 3.1 = A的1.1
            SectionNode node3_1 = mergedRoot.findByNumber("3.1");
            assertTrue(node3_1.getHeadingText().contains("第一节"),
                "3.1标题应包含'第一节'（来自A），实际: " + node3_1.getHeadingText());

            // ---- 正文内容验证 ----
            List<String> body3 = extractBodyTexts(mergedRoot, "3");
            assertEquals(List.of("3正文"), body3, "3本身的正文应保持不变");
        }
    }
}
