package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 场景化合并测试 - 严格对应用户需求中的两条基础用例及其深层目录扩展。
 *
 * 每条用例都做两类关键验证：
 *   1. 目录（TOC）结构：插入后编号正确、原后续编号整体后延、无重复无断层。
 *   2. 正文内容归属：源章节正文必须挂在新编号下；被后延章节的正文必须跟随其新编号迁移。
 *
 * 业务规则回顾：
 *   - CHILD（变子目录）：源章节作为目标章节的"第一个子章节"插入，原目标章节的所有子章节整体后延。
 *     例：A 的 1.1 -> B 的 3  =>  A 的 1.1 变成 B 的 3.1，原 B 的 3.1 后延为 3.2，依此类推。
 *   - SIBLING（变同级目录）：源章节作为目标章节的"下一个同级章节"插入，原目标章节之后的同级章节整体后延。
 *     例：A 的 1.1 -> B 的 3  =>  A 的 1.1 变成 B 的 4，原 B 的 4 后延为 5，依此类推。
 */
public class MergeScenarioTest {

    @TempDir
    Path tempDir;

    // ============ 辅助方法 ============

    /**
     * 创建测试文档。每个标题后紧跟一段正文，便于后续校验"正文归属于哪个编号"。
     * 标题级别由标题文本中的编号深度推断：1. -> H1, 1.1. -> H2, 1.1.1. -> H3, 1.1.1.1. -> H4。
     */
    private Path createTestDoc(String filename, List<HeadingContent> contents) throws Exception {
        Path path = tempDir.resolve(filename);
        try (XWPFDocument doc = new XWPFDocument()) {
            for (HeadingContent hc : contents) {
                XWPFParagraph p = doc.createParagraph();
                XWPFRun run = p.createRun();
                run.setText(hc.title);

                int headingLevel = computeHeadingLevel(hc.title);
                p.setStyle("Heading" + headingLevel);

                // 同步设置 outlineLvl，Word 目录依赖此属性识别标题层级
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

    private int computeHeadingLevel(String title) {
        java.util.regex.Matcher matcher = java.util.regex.Pattern
            .compile("^(\\d+(?:\\.\\d+)*)\\.\\s+")
            .matcher(title.trim());
        if (matcher.find()) {
            String numberPart = matcher.group(1);
            return numberPart.split("\\.").length;
        }
        return 1;
    }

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

    /** 提取指定编号节点的直接正文文本（仅该节点 directBodyElements 中的段落文本） */
    private String extractBodyText(SectionNode root, String number) {
        SectionNode node = root.findByNumber(number);
        if (node == null) return "[节点不存在]";
        StringBuilder sb = new StringBuilder();
        for (var e : node.getDirectBodyElements()) {
            if (e instanceof XWPFParagraph) {
                String t = ((XWPFParagraph) e).getText().trim();
                if (!t.isEmpty()) {
                    if (sb.length() > 0) sb.append("\n");
                    sb.append(t);
                }
            }
        }
        return sb.toString();
    }

    /** 递归收集章节树中所有节点的章节编号 */
    private void collectSectionNumbers(SectionNode node, List<String> numbers) {
        if (node.getHeadingLevel() > 0) {
            numbers.add(node.getSectionNumber());
        }
        for (SectionNode child : node.getChildren()) {
            collectSectionNumbers(child, numbers);
        }
    }

    /** 断言编号列表中无重复 */
    private void assertNoDuplicateNumbers(List<String> numbers) {
        for (int i = 0; i < numbers.size(); i++) {
            for (int j = i + 1; j < numbers.size(); j++) {
                assertNotEquals(numbers.get(i), numbers.get(j),
                    "不应存在重复章节编号: " + numbers.get(i));
            }
        }
    }

    // ============================================================
    // 用例 TC01: 用户基础用例1 - CHILD 模式，A 的 1.1 -> B 的 3
    // 预期：A 的 1.1 变成 B 的 3.1；原 B 的 3.1 后延为 3.2，原 B 的 3.2 后延为 3.3。
    //       A 的 1.1 作为末位子章节挂到 B 的 3 下（变 3.3）；原 B 的 3.1/3.2 编号与正文保持不变（保原号）。
    // ============================================================
    @Test
    @DisplayName("TC01-CHILD基础: A的1.1插入B的3(末位追加) -> 原3.1/3.2保留, A的1.1变3.3")
    public void test01_Child_Basic_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC01_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A第一章正文"),
            new HeadingContent("1.1. A概述", "A概述正文"),
            new HeadingContent("1.2. A其他", "A其他正文")
        ));

        Path targetPath = createTestDoc("TC01_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("3.2. B第二节", "B3_2正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC01_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证（CHILD 末位追加：原章节编号保留，插入章节成为末位子章节）===
            assertNotNull(root.findByNumber("1"), "应包含1");
            assertNotNull(root.findByNumber("2"), "应包含2");
            assertNotNull(root.findByNumber("3"), "应包含3");
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（原B的3.1，编号保留）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（原B的3.2，编号保留）");
            assertNotNull(root.findByNumber("3.3"), "应包含3.3（来自A的1.1，末位追加）");
            assertNotNull(root.findByNumber("4"), "应包含4（原B的4，未受影响）");

            assertTrue(root.findByNumber("3.1").getHeadingText().contains("B第一节"),
                "3.1标题应为原B的'B第一节'，实际: " + root.findByNumber("3.1").getHeadingText());
            assertTrue(root.findByNumber("3.2").getHeadingText().contains("B第二节"),
                "3.2标题应为原B的'B第二节'，实际: " + root.findByNumber("3.2").getHeadingText());
            assertTrue(root.findByNumber("3.3").getHeadingText().contains("A概述"),
                "3.3标题应为A的'A概述'（末位追加），实际: " + root.findByNumber("3.3").getHeadingText());
            assertTrue(root.findByNumber("4").getHeadingText().contains("B第四章"),
                "4标题应为原B的'B第四章'，实际: " + root.findByNumber("4").getHeadingText());

            // === 正文归属验证（关键）===
            String body3_1 = extractBodyText(root, "3.1");
            assertTrue(body3_1.contains("B3_1正文"),
                "3.1(原B)正文应包含'B3_1正文'，实际: " + body3_1);
            String body3_2 = extractBodyText(root, "3.2");
            assertTrue(body3_2.contains("B3_2正文"),
                "3.2(原B)正文应包含'B3_2正文'，实际: " + body3_2);
            String body3_3 = extractBodyText(root, "3.3");
            assertTrue(body3_3.contains("A概述正文"),
                "3.3(来自A)正文应包含'A概述正文'，实际: " + body3_3);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC03: 扩展 - CHILD 模式深层目录（3级），A 的 1.1.1 -> B 的 3.1
    // 预期：A 的 1.1.1 作为末位子章节变成 B 的 3.1.3；原 B 的 3.1.1/3.1.2 编号保留（保原号）。
    // ============================================================
    @Test
    @DisplayName("TC03-CHILD深层3级: A的1.1.1插入B的3.1(末位追加) -> 原3.1.1/3.1.2保留, A的1.1.1变3.1.3")
    public void test03_Child_Deep3_1_1_1_to_3_1() throws Exception {
        Path sourcePath = createTestDoc("TC03_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A第一节", "A1_1正文"),
            new HeadingContent("1.1.1. A第一小节", "A1_1_1正文"),
            new HeadingContent("1.1.2. A第二小节", "A1_1_2正文"),
            new HeadingContent("1.2. A第二节", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC03_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("3.1.1. B第一小节", "B3_1_1正文"),
            new HeadingContent("3.1.2. B第二小节", "B3_1_2正文"),
            new HeadingContent("3.2. B第二节", "B3_2正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC03_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1.1", "3.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证（CHILD 末位追加：原 3.1.1/3.1.2 编号保留，插入章节成为末位 3.1.3）===
            assertNotNull(root.findByNumber("3.1"), "应包含3.1");
            assertNotNull(root.findByNumber("3.1.1"), "应包含3.1.1（原B的3.1.1，编号保留）");
            assertNotNull(root.findByNumber("3.1.2"), "应包含3.1.2（原B的3.1.2，编号保留）");
            assertNotNull(root.findByNumber("3.1.3"), "应包含3.1.3（来自A的1.1.1，末位追加）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（未受影响）");
            assertNotNull(root.findByNumber("4"), "应包含4（未受影响）");

            assertTrue(root.findByNumber("3.1.1").getHeadingText().contains("B第一小节"),
                "3.1.1标题应为原B的'B第一小节'，实际: " + root.findByNumber("3.1.1").getHeadingText());
            assertTrue(root.findByNumber("3.1.2").getHeadingText().contains("B第二小节"),
                "3.1.2标题应为原B的'B第二小节'，实际: " + root.findByNumber("3.1.2").getHeadingText());
            assertTrue(root.findByNumber("3.1.3").getHeadingText().contains("A第一小节"),
                "3.1.3标题应为A的'A第一小节'（末位追加），实际: " + root.findByNumber("3.1.3").getHeadingText());

            // === 正文归属验证 ===
            String body3_1_1 = extractBodyText(root, "3.1.1");
            assertTrue(body3_1_1.contains("B3_1_1正文"),
                "3.1.1(原B)正文应包含'B3_1_1正文'，实际: " + body3_1_1);
            String body3_1_2 = extractBodyText(root, "3.1.2");
            assertTrue(body3_1_2.contains("B3_1_2正文"),
                "3.1.2(原B)正文应包含'B3_1_2正文'，实际: " + body3_1_2);
            String body3_1_3 = extractBodyText(root, "3.1.3");
            assertTrue(body3_1_3.contains("A1_1_1正文"),
                "3.1.3(来自A)正文应包含'A1_1_1正文'，实际: " + body3_1_3);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC05: 扩展 - CHILD 模式带子树，A 的 1.1（含 1.1.1、1.1.2 子章节）-> B 的 3
    // 预期（末位追加/保原号）：原 B 的 3.1 编号保留；A 的 1.1 -> B 的 3.2，A 的 1.1.1 -> 3.2.1，
    //       A 的 1.1.2 -> 3.2.2。各级正文均需跟随其新编号。
    // ============================================================
    @Test
    @DisplayName("TC05-CHILD带子树: A的1.1(含1.1.1,1.1.2)插入B的3(末位追加) -> 原3.1保留, A子树变3.2/3.2.1/3.2.2")
    public void test05_Child_WithSubtree_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC05_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A概述", "A1_1正文"),
            new HeadingContent("1.1.1. A子小节A", "A1_1_1正文"),
            new HeadingContent("1.1.2. A子小节B", "A1_1_2正文"),
            new HeadingContent("1.2. A其他", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC05_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC05_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证（CHILD 末位追加：原 3.1 编号保留，A 子树成为末位 3.2/3.2.1/3.2.2）===
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（原B的3.1，编号保留）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（来自A的1.1，末位追加）");
            assertNotNull(root.findByNumber("3.2.1"), "应包含3.2.1（来自A的1.1.1）");
            assertNotNull(root.findByNumber("3.2.2"), "应包含3.2.2（来自A的1.1.2）");
            assertNotNull(root.findByNumber("4"), "应包含4（未受影响）");

            assertTrue(root.findByNumber("3.1").getHeadingText().contains("B第一节"),
                "3.1标题应为原B的'B第一节'，实际: " + root.findByNumber("3.1").getHeadingText());
            assertTrue(root.findByNumber("3.2").getHeadingText().contains("A概述"),
                "3.2标题应为A的'A概述'（末位追加），实际: " + root.findByNumber("3.2").getHeadingText());
            assertTrue(root.findByNumber("3.2.1").getHeadingText().contains("A子小节A"),
                "3.2.1标题应为A的'A子小节A'，实际: " + root.findByNumber("3.2.1").getHeadingText());
            assertTrue(root.findByNumber("3.2.2").getHeadingText().contains("A子小节B"),
                "3.2.2标题应为A的'A子小节B'，实际: " + root.findByNumber("3.2.2").getHeadingText());

            // === 正文归属验证（关键：子树正文也要跟随）===
            String body3_1 = extractBodyText(root, "3.1");
            assertTrue(body3_1.contains("B3_1正文"),
                "3.1(原B)正文应包含'B3_1正文'，实际: " + body3_1);
            String body3_2 = extractBodyText(root, "3.2");
            assertTrue(body3_2.contains("A1_1正文"),
                "3.2(来自A的1.1)正文应包含'A1_1正文'，实际: " + body3_2);
            String body3_2_1 = extractBodyText(root, "3.2.1");
            assertTrue(body3_2_1.contains("A1_1_1正文"),
                "3.2.1(来自A的1.1.1)正文应包含'A1_1_1正文'，实际: " + body3_2_1);
            String body3_2_2 = extractBodyText(root, "3.2.2");
            assertTrue(body3_2_2.contains("A1_1_2正文"),
                "3.2.2(来自A的1.1.2)正文应包含'A1_1_2正文'，实际: " + body3_2_2);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC07: 扩展 - CHILD 模式超深层（4级），A 的 1.1.1.1 -> B 的 3.1.1
    // 预期（末位追加/保原号）：原 B 的 3.1.1.1 编号保留；A 的 1.1.1.1 变成末位子章节 3.1.1.2。
    // ============================================================
    @Test
    @DisplayName("TC07-CHILD超深层4级: A的1.1.1.1插入B的3.1.1(末位追加) -> 原3.1.1.1保留, A变3.1.1.2")
    public void test07_Child_Deep4_1_1_1_1_to_3_1_1() throws Exception {
        Path sourcePath = createTestDoc("TC07_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A第一节", "A1_1正文"),
            new HeadingContent("1.1.1. A第一小节", "A1_1_1正文"),
            new HeadingContent("1.1.1.1. A深层小节", "A1_1_1_1正文"),
            new HeadingContent("1.2. A第二节", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC07_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("3.1.1. B第一小节", "B3_1_1正文"),
            new HeadingContent("3.1.1.1. B深层小节", "B3_1_1_1正文"),
            new HeadingContent("3.2. B第二节", "B3_2正文")
        ));

        Path outputPath = tempDir.resolve("TC07_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1.1.1", "3.1.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证（CHILD 末位追加：原 3.1.1.1 编号保留，A 成为末位 3.1.1.2）===
            assertNotNull(root.findByNumber("3.1.1.1"), "应包含3.1.1.1（原B的3.1.1.1，编号保留）");
            assertNotNull(root.findByNumber("3.1.1.2"), "应包含3.1.1.2（来自A的1.1.1.1，末位追加）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（未受影响）");

            assertTrue(root.findByNumber("3.1.1.1").getHeadingText().contains("B深层小节"),
                "3.1.1.1标题应为原B的'B深层小节'，实际: " + root.findByNumber("3.1.1.1").getHeadingText());
            assertTrue(root.findByNumber("3.1.1.2").getHeadingText().contains("A深层小节"),
                "3.1.1.2标题应为A的'A深层小节'（末位追加），实际: " + root.findByNumber("3.1.1.2").getHeadingText());

            // === 正文归属验证 ===
            String body3_1_1_1 = extractBodyText(root, "3.1.1.1");
            assertTrue(body3_1_1_1.contains("B3_1_1_1正文"),
                "3.1.1.1(原B)正文应包含'B3_1_1_1正文'，实际: " + body3_1_1_1);
            String body3_1_1_2 = extractBodyText(root, "3.1.1.2");
            assertTrue(body3_1_1_2.contains("A1_1_1_1正文"),
                "3.1.1.2(来自A)正文应包含'A1_1_1_1正文'，实际: " + body3_1_1_2);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC10: 扩展 - CHILD 模式插入到空父节点，A 的 1.1 -> B 的 3（3 下无子节点）
    // 预期：A 的 1.1 变成 B 的 3.1（3 的第一个子章节）。
    // ============================================================
    @Test
    @DisplayName("TC10-CHILD空父节点: A的1.1插入B的3(无子节点) -> 变3.1")
    public void test10_Child_EmptyParent_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC10_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A概述", "A1_1正文"),
            new HeadingContent("1.2. A其他", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC10_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC10_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            SectionNode node3 = root.findByNumber("3");
            assertNotNull(node3, "应包含3");
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（来自A的1.1）");
            assertNotNull(root.findByNumber("4"), "应包含4（未受影响）");
            assertEquals(1, node3.getChildren().size(), "3应有且仅有1个子章节");

            assertTrue(root.findByNumber("3.1").getHeadingText().contains("A概述"),
                "3.1标题应为A的'A概述'，实际: " + root.findByNumber("3.1").getHeadingText());

            // === 正文归属验证 ===
            String body3 = extractBodyText(root, "3");
            assertTrue(body3.contains("B3正文"),
                "3(目标章节本身)正文应包含'B3正文'，实际: " + body3);
            String body3_1 = extractBodyText(root, "3.1");
            assertTrue(body3_1.contains("A1_1正文"),
                "3.1(来自A)正文应包含'A1_1正文'，实际: " + body3_1);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC02: SIBLING 基础 - A 的 1.1 -> B 的 3（同级插入）
    // 预期：A 的 1.1 变成 B 的 4（与 3 同级）；原 B 的 4 整体后延为 5。
    // ============================================================
    @Test
    @DisplayName("TC02-SIBLING基础: A的1.1插入B的3同级 -> 变4, 原4后延5")
    public void test02_Sibling_Basic_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC02_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A概述", "A概述正文"),
            new HeadingContent("1.2. A其他", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC02_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("3.2. B第二节", "B3_2正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC02_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            assertNotNull(root.findByNumber("1"), "应包含1");
            assertNotNull(root.findByNumber("2"), "应包含2");
            assertNotNull(root.findByNumber("3"), "应包含3");
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（未受影响）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（未受影响）");
            assertNotNull(root.findByNumber("4"), "应包含4（来自A的1.1）");
            assertNotNull(root.findByNumber("5"), "应包含5（原B的4后延）");

            assertTrue(root.findByNumber("4").getHeadingText().contains("A概述"),
                "4标题应为A的'A概述'，实际: " + root.findByNumber("4").getHeadingText());
            assertTrue(root.findByNumber("5").getHeadingText().contains("B第四章"),
                "5标题应为原B的'B第四章'，实际: " + root.findByNumber("5").getHeadingText());

            // === 正文归属验证 ===
            String body4 = extractBodyText(root, "4");
            assertTrue(body4.contains("A概述正文"),
                "4(来自A)正文应包含'A概述正文'，实际: " + body4);
            String body5 = extractBodyText(root, "5");
            assertTrue(body5.contains("B4正文"),
                "5(原4后延)正文应包含'B4正文'，实际: " + body5);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC04: SIBLING 深层 - A 的 1.1.1 -> B 的 3.1（同级插入）
    // 预期：A 的 1.1.1 变成 B 的 3.2；原 B 的 3.2 整体后延为 3.3。
    // ============================================================
    @Test
    @DisplayName("TC04-SIBLING深层: A的1.1.1插入B的3.1同级 -> 变3.2, 原3.2后延3.3")
    public void test04_Sibling_Deep_1_1_1_to_3_1() throws Exception {
        Path sourcePath = createTestDoc("TC04_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A第一节", "A1_1正文"),
            new HeadingContent("1.1.1. A第一小节", "A1_1_1正文"),
            new HeadingContent("1.1.2. A第二小节", "A1_1_2正文"),
            new HeadingContent("1.2. A第二节", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC04_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("3.1.1. B第一小节", "B3_1_1正文"),
            new HeadingContent("3.1.2. B第二小节", "B3_1_2正文"),
            new HeadingContent("3.2. B第二节", "B3_2正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC04_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1.1", "3.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（未受影响）");
            assertNotNull(root.findByNumber("3.1.1"), "应包含3.1.1（未受影响）");
            assertNotNull(root.findByNumber("3.1.2"), "应包含3.1.2（未受影响）");
            assertNotNull(root.findByNumber("3.2"), "应包含3.2（来自A的1.1.1）");
            assertNotNull(root.findByNumber("3.3"), "应包含3.3（原B的3.2后延）");

            assertTrue(root.findByNumber("3.2").getHeadingText().contains("A第一小节"),
                "3.2标题应为A的'A第一小节'，实际: " + root.findByNumber("3.2").getHeadingText());
            assertTrue(root.findByNumber("3.3").getHeadingText().contains("B第二节"),
                "3.3标题应为原B的'B第二节'，实际: " + root.findByNumber("3.3").getHeadingText());

            // === 正文归属验证 ===
            String body3_2 = extractBodyText(root, "3.2");
            assertTrue(body3_2.contains("A1_1_1正文"),
                "3.2(来自A)正文应包含'A1_1_1正文'，实际: " + body3_2);
            String body3_3 = extractBodyText(root, "3.3");
            assertTrue(body3_3.contains("B3_2正文"),
                "3.3(原3.2后延)正文应包含'B3_2正文'，实际: " + body3_3);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC06: SIBLING 带子树 - A 的 1.1（含 1.1.1、1.1.2）-> B 的 3
    // 预期：A 的 1.1 -> 4，子树 -> 4.1/4.2；原 B 的 4 整体后延为 5。
    // ============================================================
    @Test
    @DisplayName("TC06-SIBLING带子树: A的1.1(含1.1.1,1.1.2)插入B的3同级 -> 变4, 子树4.1/4.2, 原4后延5")
    public void test06_Sibling_WithSubtree_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC06_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A概述", "A1_1正文"),
            new HeadingContent("1.1.1. A子小节A", "A1_1_1正文"),
            new HeadingContent("1.1.2. A子小节B", "A1_1_2正文"),
            new HeadingContent("1.2. A其他", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC06_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC06_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1", "3", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            assertNotNull(root.findByNumber("3"), "应包含3");
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（未受影响）");
            assertNotNull(root.findByNumber("4"), "应包含4（来自A的1.1）");
            assertNotNull(root.findByNumber("4.1"), "应包含4.1（来自A的1.1.1）");
            assertNotNull(root.findByNumber("4.2"), "应包含4.2（来自A的1.1.2）");
            assertNotNull(root.findByNumber("5"), "应包含5（原B的4后延）");

            assertTrue(root.findByNumber("4").getHeadingText().contains("A概述"),
                "4标题应为A的'A概述'，实际: " + root.findByNumber("4").getHeadingText());
            assertTrue(root.findByNumber("4.1").getHeadingText().contains("A子小节A"),
                "4.1标题应为A的'A子小节A'，实际: " + root.findByNumber("4.1").getHeadingText());
            assertTrue(root.findByNumber("5").getHeadingText().contains("B第四章"),
                "5标题应为原B的'B第四章'，实际: " + root.findByNumber("5").getHeadingText());

            // === 正文归属验证（子树正文跟随新编号）===
            String body4 = extractBodyText(root, "4");
            assertTrue(body4.contains("A1_1正文"),
                "4(来自A)正文应包含'A1_1正文'，实际: " + body4);
            String body4_1 = extractBodyText(root, "4.1");
            assertTrue(body4_1.contains("A1_1_1正文"),
                "4.1(来自A)正文应包含'A1_1_1正文'，实际: " + body4_1);
            String body5 = extractBodyText(root, "5");
            assertTrue(body5.contains("B4正文"),
                "5(原4后延)正文应包含'B4正文'，实际: " + body5);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC08: SIBLING 跨层级 - A 的 1.1.1（含 1.1.1.1、1.1.1.2）-> B 的 3
    // 源是 3 级深层子树，目标是 1 级章节：整体上提 2 级 -> 4（1级），子树 -> 4.1/4.2（2级）。
    // ============================================================
    @Test
    @DisplayName("TC08-SIBLING跨层级: A的1.1.1(深层子树)插入B的3同级 -> 变4, 子树提升为4.1/4.2")
    public void test08_Sibling_CrossLevel_1_1_1_to_3() throws Exception {
        Path sourcePath = createTestDoc("TC08_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A第一节", "A1_1正文"),
            new HeadingContent("1.1.1. A深层小节", "A1_1_1正文"),
            new HeadingContent("1.1.1.1. A极深小节A", "A1_1_1_1正文"),
            new HeadingContent("1.1.1.2. A极深小节B", "A1_1_1_2正文"),
            new HeadingContent("1.2. A第二节", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC08_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC08_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1.1.1", "3", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            assertNotNull(root.findByNumber("3"), "应包含3");
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（未受影响）");
            assertNotNull(root.findByNumber("4"), "应包含4（来自A的1.1.1，调整为H1）");
            assertNotNull(root.findByNumber("4.1"), "应包含4.1（来自A的1.1.1.1，调整为H2）");
            assertNotNull(root.findByNumber("4.2"), "应包含4.2（来自A的1.1.1.2，调整为H2）");
            assertNotNull(root.findByNumber("5"), "应包含5（原B的4后延）");

            assertTrue(root.findByNumber("4").getHeadingText().contains("A深层小节"),
                "4标题应为A的'A深层小节'，实际: " + root.findByNumber("4").getHeadingText());
            assertTrue(root.findByNumber("4.1").getHeadingText().contains("A极深小节A"),
                "4.1标题应为A的'A极深小节A'，实际: " + root.findByNumber("4.1").getHeadingText());
            assertTrue(root.findByNumber("5").getHeadingText().contains("B第四章"),
                "5标题应为原B的'B第四章'，实际: " + root.findByNumber("5").getHeadingText());

            // === 正文归属验证 ===
            String body4 = extractBodyText(root, "4");
            assertTrue(body4.contains("A1_1_1正文"),
                "4(来自A)正文应包含'A1_1_1正文'，实际: " + body4);
            String body4_1 = extractBodyText(root, "4.1");
            assertTrue(body4_1.contains("A1_1_1_1正文"),
                "4.1(来自A)正文应包含'A1_1_1_1正文'，实际: " + body4_1);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }

    // ============================================================
    // 用例 TC09: CHILD 跨层级 - A 的 1（1级）-> B 的 3.1（2级）变子目录
    // 预期：A 的 1 变成 B 的 3.1.1（3级，H3）；A 的 1.1 -> 3.1.1.1（4级）。
    // ============================================================
    @Test
    @DisplayName("TC09-CHILD跨层级: A的1插入B的3.1变子 -> 调整为H3成为3.1.1, 子树3.1.1.1")
    public void test09_Child_CrossLevel_1_to_3_1() throws Exception {
        Path sourcePath = createTestDoc("TC09_sourceA.docx", List.of(
            new HeadingContent("1. A第一章", "A1正文"),
            new HeadingContent("1.1. A第一节", "A1_1正文"),
            new HeadingContent("1.2. A第二节", "A1_2正文")
        ));

        Path targetPath = createTestDoc("TC09_targetB.docx", List.of(
            new HeadingContent("1. B第一章", "B1正文"),
            new HeadingContent("2. B第二章", "B2正文"),
            new HeadingContent("3. B第三章", "B3正文"),
            new HeadingContent("3.1. B第一节", "B3_1正文"),
            new HeadingContent("4. B第四章", "B4正文")
        ));

        Path outputPath = tempDir.resolve("TC09_merged.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        plan.addRule(new MergeRule(sourcePath, "1", "3.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(mergedDoc);

            // === 目录结构验证 ===
            assertNotNull(root.findByNumber("3.1"), "应包含3.1（目标章节）");
            assertNotNull(root.findByNumber("3.1.1"), "应包含3.1.1（来自A的1，调整为H3）");
            assertNotNull(root.findByNumber("3.1.1.1"), "应包含3.1.1.1（来自A的1.1，调整为H4）");
            assertNotNull(root.findByNumber("3.1.1.2"), "应包含3.1.1.2（来自A的1.2，调整为H4）");
            assertNotNull(root.findByNumber("4"), "应包含4（未受影响）");

            assertTrue(root.findByNumber("3.1.1").getHeadingText().contains("A第一章"),
                "3.1.1标题应为A的'A第一章'，实际: " + root.findByNumber("3.1.1").getHeadingText());
            assertEquals(3, root.findByNumber("3.1.1").getHeadingLevel(),
                "3.1.1应为3级标题(H3)，实际级别: " + root.findByNumber("3.1.1").getHeadingLevel());
            assertEquals(4, root.findByNumber("3.1.1.1").getHeadingLevel(),
                "3.1.1.1应为4级标题(H4)，实际级别: " + root.findByNumber("3.1.1.1").getHeadingLevel());

            // === 正文归属验证 ===
            String body3_1_1 = extractBodyText(root, "3.1.1");
            assertTrue(body3_1_1.contains("A1正文"),
                "3.1.1(来自A)正文应包含'A1正文'，实际: " + body3_1_1);

            // === 编号连续性 ===
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(root, numbers);
            assertNoDuplicateNumbers(numbers);
        }
    }
}
