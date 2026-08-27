package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

/**
 * 合并功能验证程序 - 不依赖测试框架，直接运行验证
 */
public class MergeFunctionVerify {

    public static void main(String[] args) throws Exception {
        System.out.println("==================================================");
        System.out.println("       DOCX章节合并功能验证");
        System.out.println("==================================================");

        Path tempDir = Files.createTempDirectory("merge_test");
        System.out.println("临时目录: " + tempDir);
        System.out.println();

        boolean allPassed = true;

        try {
            allPassed &= test1_ChildMode_Basic(tempDir);
            allPassed &= test2_SiblingMode_Basic(tempDir);
            allPassed &= test3_ChildMode_Deep(tempDir);
            allPassed &= test4_SiblingMode_Deep(tempDir);
            allPassed &= test5_NumberingContinuity(tempDir);
            allPassed &= test6_ContentCompleteness(tempDir);
        } finally {
            // 清理临时文件
            cleanup(tempDir);
        }

        System.out.println();
        System.out.println("==================================================");
        if (allPassed) {
            System.out.println("       所有测试通过!");
        } else {
            System.out.println("       部分测试失败!");
        }
        System.out.println("==================================================");
        System.exit(allPassed ? 0 : 1);
    }

    // ============ 测试1: CHILD模式 - 基本场景 ============
    private static boolean test1_ChildMode_Basic(Path tempDir) throws Exception {
        System.out.println("【测试1】CHILD模式: 源1.1插入目标2下 -> 变为2.1, 原2.1后延为2.2");
        System.out.println("--------------------------------------------------");

        // 创建源文档A
        Path sourcePath = createTestDoc(tempDir, "sourceA.docx", new String[][]{
            {"1. 第一章", "第一章正文"},
            {"1.1. 第一节", "第一节正文"},
            {"1.2. 第二节", "第二节正文"},
            {"2. 第二章", "第二章正文"}
        });

        // 创建目标文档B
        Path targetPath = createTestDoc(tempDir, "targetB.docx", new String[][]{
            {"1. 目标第一章", "目标第一章正文"},
            {"2. 目标第二章", "目标第二章正文"},
            {"2.1. 目标第一节", "目标第一节正文"},
            {"2.2. 目标第二节", "目标第二节正文"},
            {"3. 目标第三章", "目标第三章正文"}
        });

        // 验证源和目标文档结构
        printDocStructure("源文档A", sourcePath);
        printDocStructure("目标文档B", targetPath);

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
            System.out.println(mergedRoot.toTreeString(0));

            // 验证目录结构
            boolean has2_1 = mergedRoot.findByNumber("2.1") != null;
            boolean has2_2 = mergedRoot.findByNumber("2.2") != null;
            boolean has2_3 = mergedRoot.findByNumber("2.3") != null;
            boolean has3 = mergedRoot.findByNumber("3") != null;

            SectionNode node2_1 = mergedRoot.findByNumber("2.1");
            SectionNode node2_2 = mergedRoot.findByNumber("2.2");
            SectionNode node2_3 = mergedRoot.findByNumber("2.3");

            boolean ok = true;

            if (!has2_1) {
                System.out.println("  [失败] 应包含2.1章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.1标题: " + node2_1.getHeadingText());
                if (!node2_1.getHeadingText().contains("第一节")) {
                    System.out.println("  [失败] 2.1标题应包含'第一节'");
                    ok = false;
                }
            }

            if (!has2_2) {
                System.out.println("  [失败] 应包含2.2章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.2标题: " + node2_2.getHeadingText());
                if (!node2_2.getHeadingText().contains("目标第一节")) {
                    System.out.println("  [失败] 2.2标题应包含'目标第一节'");
                    ok = false;
                }
            }

            if (!has2_3) {
                System.out.println("  [失败] 应包含2.3章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.3标题: " + node2_3.getHeadingText());
                if (!node2_3.getHeadingText().contains("目标第二节")) {
                    System.out.println("  [失败] 2.3标题应包含'目标第二节'");
                    ok = false;
                }
            }

            if (!has3) {
                System.out.println("  [失败] 应包含3章节");
                ok = false;
            } else {
                System.out.println("  [通过] 3标题: " + mergedRoot.findByNumber("3").getHeadingText());
            }

            // 验证正文内容也被插入
            List<String> texts = getAllParagraphTexts(mergedDoc);
            boolean hasSourceBody = texts.stream().anyMatch(t -> t.contains("第一节正文"));
            if (!hasSourceBody) {
                System.out.println("  [失败] 应包含来自A的正文内容'第一节正文'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含来自A的正文内容'第一节正文'");
            }

            System.out.println(ok ? "  [测试1通过]" : "  [测试1失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 测试2: SIBLING模式 - 基本场景 ============
    private static boolean test2_SiblingMode_Basic(Path tempDir) throws Exception {
        System.out.println("【测试2】SIBLING模式: 源1.1插入目标2同级 -> 变为3, 原3后延为4");
        System.out.println("--------------------------------------------------");

        Path sourcePath = createTestDoc(tempDir, "sourceA_sibling.docx", new String[][]{
            {"1. 第一章", "第一章正文"},
            {"1.1. 第一节", "第一节正文"},
            {"1.2. 第二节", "第二节正文"},
            {"2. 第二章", "第二章正文"}
        });

        Path targetPath = createTestDoc(tempDir, "targetB_sibling.docx", new String[][]{
            {"1. 目标第一章", "目标第一章正文"},
            {"2. 目标第二章", "目标第二章正文"},
            {"2.1. 目标第一节", "目标第一节正文"},
            {"3. 目标第三章", "目标第三章正文"},
            {"4. 目标第四章", "目标第四章正文"}
        });

        Path outputPath = tempDir.resolve("merged_sibling.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.SIBLING);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(SIBLING模式) =====");
            System.out.println(mergedRoot.toTreeString(0));

            boolean ok = true;

            SectionNode node3 = mergedRoot.findByNumber("3");
            SectionNode node4 = mergedRoot.findByNumber("4");
            SectionNode node5 = mergedRoot.findByNumber("5");

            if (node3 == null) {
                System.out.println("  [失败] 应包含3章节");
                ok = false;
            } else {
                System.out.println("  [通过] 3标题: " + node3.getHeadingText());
                if (!node3.getHeadingText().contains("第一节")) {
                    System.out.println("  [失败] 3标题应包含'第一节'");
                    ok = false;
                }
            }

            if (node4 == null) {
                System.out.println("  [失败] 应包含4章节");
                ok = false;
            } else {
                System.out.println("  [通过] 4标题: " + node4.getHeadingText());
                if (!node4.getHeadingText().contains("目标第三章")) {
                    System.out.println("  [失败] 4标题应包含'目标第三章'");
                    ok = false;
                }
            }

            if (node5 == null) {
                System.out.println("  [失败] 应包含5章节");
                ok = false;
            } else {
                System.out.println("  [通过] 5标题: " + node5.getHeadingText());
                if (!node5.getHeadingText().contains("目标第四章")) {
                    System.out.println("  [失败] 5标题应包含'目标第四章'");
                    ok = false;
                }
            }

            List<String> texts = getAllParagraphTexts(mergedDoc);
            boolean hasSourceBody = texts.stream().anyMatch(t -> t.contains("第一节正文"));
            if (!hasSourceBody) {
                System.out.println("  [失败] 应包含来自A的正文内容'第一节正文'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含来自A的正文内容'第一节正文'");
            }

            System.out.println(ok ? "  [测试2通过]" : "  [测试2失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 测试3: CHILD模式 - 深层目录 ============
    private static boolean test3_ChildMode_Deep(Path tempDir) throws Exception {
        System.out.println("【测试3】CHILD模式-深层: 源1.1.1插入目标2.1下 -> 变为2.1.1, 原2.1.1后延为2.1.2");
        System.out.println("--------------------------------------------------");

        Path sourcePath = createTestDoc(tempDir, "sourceA_deep.docx", new String[][]{
            {"1. 第一章", "第一章正文"},
            {"1.1. 第一节", "第一节正文"},
            {"1.1.1. 第一小节", "第一小节正文"},
            {"1.1.2. 第二小节", "第二小节正文"},
            {"1.2. 第二节", "第二节正文"}
        });

        Path targetPath = createTestDoc(tempDir, "targetB_deep.docx", new String[][]{
            {"1. 目标第一章", "目标第一章正文"},
            {"2. 目标第二章", "目标第二章正文"},
            {"2.1. 目标第一节", "目标第一节正文"},
            {"2.1.1. 目标第一小节", "目标第一小节正文"},
            {"2.1.2. 目标第二小节", "目标第二小节正文"},
            {"2.2. 目标第二节", "目标第二节正文"},
            {"3. 目标第三章", "目标第三章正文"}
        });

        Path outputPath = tempDir.resolve("merged_child_deep.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1.1", "2.1", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(CHILD深层) =====");
            System.out.println(mergedRoot.toTreeString(0));

            boolean ok = true;

            SectionNode node2_1_1 = mergedRoot.findByNumber("2.1.1");
            SectionNode node2_1_2 = mergedRoot.findByNumber("2.1.2");
            SectionNode node2_1_3 = mergedRoot.findByNumber("2.1.3");

            if (node2_1_1 == null) {
                System.out.println("  [失败] 应包含2.1.1章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.1.1标题: " + node2_1_1.getHeadingText());
                if (!node2_1_1.getHeadingText().contains("第一小节")) {
                    System.out.println("  [失败] 2.1.1标题应包含'第一小节'");
                    ok = false;
                }
            }

            if (node2_1_2 == null) {
                System.out.println("  [失败] 应包含2.1.2章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.1.2标题: " + node2_1_2.getHeadingText());
                if (!node2_1_2.getHeadingText().contains("目标第一小节")) {
                    System.out.println("  [失败] 2.1.2标题应包含'目标第一小节'");
                    ok = false;
                }
            }

            if (node2_1_3 == null) {
                System.out.println("  [失败] 应包含2.1.3章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.1.3标题: " + node2_1_3.getHeadingText());
                if (!node2_1_3.getHeadingText().contains("目标第二小节")) {
                    System.out.println("  [失败] 2.1.3标题应包含'目标第二小节'");
                    ok = false;
                }
            }

            List<String> texts = getAllParagraphTexts(mergedDoc);
            boolean hasSourceBody = texts.stream().anyMatch(t -> t.contains("第一小节正文"));
            if (!hasSourceBody) {
                System.out.println("  [失败] 应包含来自A的正文内容'第一小节正文'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含来自A的正文内容'第一小节正文'");
            }

            System.out.println(ok ? "  [测试3通过]" : "  [测试3失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 测试4: SIBLING模式 - 深层目录 ============
    private static boolean test4_SiblingMode_Deep(Path tempDir) throws Exception {
        System.out.println("【测试4】SIBLING模式-深层: 源1.1.1插入目标2.1同级 -> 变为2.2, 原2.2后延为2.3");
        System.out.println("--------------------------------------------------");

        Path sourcePath = createTestDoc(tempDir, "sourceA_sibling_deep.docx", new String[][]{
            {"1. 第一章", "第一章正文"},
            {"1.1. 第一节", "第一节正文"},
            {"1.1.1. 第一小节", "第一小节正文"},
            {"1.2. 第二节", "第二节正文"}
        });

        Path targetPath = createTestDoc(tempDir, "targetB_sibling_deep.docx", new String[][]{
            {"1. 目标第一章", "目标第一章正文"},
            {"2. 目标第二章", "目标第二章正文"},
            {"2.1. 目标第一节", "目标第一节正文"},
            {"2.2. 目标第二节", "目标第二节正文"},
            {"3. 目标第三章", "目标第三章正文"}
        });

        Path outputPath = tempDir.resolve("merged_sibling_deep.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1.1", "2.1", MergeRule.InsertMode.SIBLING);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(SIBLING深层) =====");
            System.out.println(mergedRoot.toTreeString(0));

            boolean ok = true;

            SectionNode node2_2 = mergedRoot.findByNumber("2.2");
            SectionNode node2_3 = mergedRoot.findByNumber("2.3");

            if (node2_2 == null) {
                System.out.println("  [失败] 应包含2.2章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.2标题: " + node2_2.getHeadingText());
                if (!node2_2.getHeadingText().contains("第一小节")) {
                    System.out.println("  [失败] 2.2标题应包含'第一小节'");
                    ok = false;
                }
            }

            if (node2_3 == null) {
                System.out.println("  [失败] 应包含2.3章节");
                ok = false;
            } else {
                System.out.println("  [通过] 2.3标题: " + node2_3.getHeadingText());
                if (!node2_3.getHeadingText().contains("目标第二节")) {
                    System.out.println("  [失败] 2.3标题应包含'目标第二节'");
                    ok = false;
                }
            }

            List<String> texts = getAllParagraphTexts(mergedDoc);
            boolean hasSourceBody = texts.stream().anyMatch(t -> t.contains("第一小节正文"));
            if (!hasSourceBody) {
                System.out.println("  [失败] 应包含来自A的正文内容'第一小节正文'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含来自A的正文内容'第一小节正文'");
            }

            System.out.println(ok ? "  [测试4通过]" : "  [测试4失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 测试5: 目录编号连续性验证 ============
    private static boolean test5_NumberingContinuity(Path tempDir) throws Exception {
        System.out.println("【测试5】目录编号连续性验证: 多级目录合并后编号连续正确");
        System.out.println("--------------------------------------------------");

        Path sourcePath = createTestDoc(tempDir, "sourceA_continuity.docx", new String[][]{
            {"1. A第一章", "A第一章正文"},
            {"1.1. A第一节", "A第一节正文"}
        });

        Path targetPath = createTestDoc(tempDir, "targetB_continuity.docx", new String[][]{
            {"1. B第一章", "B第一章正文"},
            {"2. B第二章", "B第二章正文"},
            {"2.1. B第一节", "B第一节正文"},
            {"2.2. B第二节", "B第二节正文"},
            {"3. B第三章", "B第三章正文"}
        });

        Path outputPath = tempDir.resolve("merged_continuity.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "2", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            SectionNode mergedRoot = SectionTreeBuilder.build(mergedDoc);
            System.out.println("===== 合并后文档章节结构(连续性验证) =====");
            System.out.println(mergedRoot.toTreeString(0));

            boolean ok = true;

            // 收集所有章节编号
            List<String> numbers = new ArrayList<>();
            collectSectionNumbers(mergedRoot, numbers);
            System.out.println("章节编号列表: " + numbers);

            // 验证所有期望的编号都存在
            if (!numbers.contains("1")) { System.out.println("  [失败] 应包含1"); ok = false; }
            else { System.out.println("  [通过] 包含1"); }

            if (!numbers.contains("2")) { System.out.println("  [失败] 应包含2"); ok = false; }
            else { System.out.println("  [通过] 包含2"); }

            if (!numbers.contains("2.1")) { System.out.println("  [失败] 应包含2.1 (来自A的1.1)"); ok = false; }
            else { System.out.println("  [通过] 包含2.1 (来自A的1.1)"); }

            if (!numbers.contains("2.2")) { System.out.println("  [失败] 应包含2.2 (原B的2.1)"); ok = false; }
            else { System.out.println("  [通过] 包含2.2 (原B的2.1)"); }

            if (!numbers.contains("2.3")) { System.out.println("  [失败] 应包含2.3 (原B的2.2)"); ok = false; }
            else { System.out.println("  [通过] 包含2.3 (原B的2.2)"); }

            if (!numbers.contains("3")) { System.out.println("  [失败] 应包含3"); ok = false; }
            else { System.out.println("  [通过] 包含3"); }

            // 验证没有重复编号
            for (int i = 0; i < numbers.size(); i++) {
                for (int j = i + 1; j < numbers.size(); j++) {
                    if (numbers.get(i).equals(numbers.get(j))) {
                        System.out.println("  [失败] 存在重复章节编号: " + numbers.get(i));
                        ok = false;
                    }
                }
            }

            System.out.println(ok ? "  [测试5通过]" : "  [测试5失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 测试6: 内容完整性验证 ============
    private static boolean test6_ContentCompleteness(Path tempDir) throws Exception {
        System.out.println("【测试6】内容完整性验证: 源章节的所有内容被正确插入目标文档");
        System.out.println("--------------------------------------------------");

        Path sourcePath = createTestDoc(tempDir, "sourceA_content.docx", new String[][]{
            {"1. 源章节", "源章节介绍"},
            {"1.1. 子章节A", "子章节A内容"},
            {"1.2. 子章节B", "子章节B内容"}
        });

        Path targetPath = createTestDoc(tempDir, "targetB_content.docx", new String[][]{
            {"1. 目标章节", "目标章节介绍"}
        });

        Path outputPath = tempDir.resolve("merged_content.docx");
        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetPath);
        plan.setOutputFile(outputPath);
        MergeRule rule = new MergeRule(sourcePath, "1.1", "1", MergeRule.InsertMode.CHILD);
        plan.addRule(rule);

        MergeExecutor.execute(plan);

        try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
            XWPFDocument mergedDoc = new XWPFDocument(fis);
            List<String> texts = getAllParagraphTexts(mergedDoc);
            System.out.println("===== 合并后文档段落文本(内容完整性) =====");
            for (String t : texts) {
                System.out.println("  - " + t);
            }

            boolean ok = true;

            // 验证目标文档的原始内容仍在
            if (!texts.stream().anyMatch(t -> t.contains("目标章节"))) {
                System.out.println("  [失败] 应包含目标章节的标题");
                ok = false;
            } else {
                System.out.println("  [通过] 包含目标章节的标题");
            }

            if (!texts.stream().anyMatch(t -> t.contains("目标章节介绍"))) {
                System.out.println("  [失败] 应包含目标章节的正文");
                ok = false;
            } else {
                System.out.println("  [通过] 包含目标章节的正文");
            }

            // 验证源文档的内容被插入
            if (!texts.stream().anyMatch(t -> t.contains("子章节A"))) {
                System.out.println("  [失败] 应包含源章节的标题'子章节A'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含源章节的标题'子章节A'");
            }

            if (!texts.stream().anyMatch(t -> t.contains("子章节A内容"))) {
                System.out.println("  [失败] 应包含源章节的正文'子章节A内容'");
                ok = false;
            } else {
                System.out.println("  [通过] 包含源章节的正文'子章节A内容'");
            }

            System.out.println(ok ? "  [测试6通过]" : "  [测试6失败]");
            System.out.println();
            return ok;
        }
    }

    // ============ 辅助方法 ============

    private static Path createTestDoc(Path dir, String filename, String[][] contents) throws Exception {
        Path path = dir.resolve(filename);
        try (XWPFDocument doc = new XWPFDocument()) {
            for (String[] entry : contents) {
                String title = entry[0];
                String body = entry[1];
                XWPFParagraph p = doc.createParagraph();
                XWPFRun run = p.createRun();
                run.setText(title);

                // 根据标题编号层级设置 Heading 样式
                int headingLevel = computeHeadingLevel(title);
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

                if (body != null && !body.isEmpty()) {
                    XWPFParagraph bodyP = doc.createParagraph();
                    XWPFRun bodyRun = bodyP.createRun();
                    bodyRun.setText(body);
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
    private static int computeHeadingLevel(String title) {
        java.util.regex.Matcher matcher = java.util.regex.Pattern
            .compile("^(\\d+(?:\\.\\d+)*)\\.\\s+")
            .matcher(title.trim());
        if (matcher.find()) {
            String numberPart = matcher.group(1);
            return numberPart.split("\\.").length;
        }
        return 1; // 默认 Heading1
    }

    private static void printDocStructure(String label, Path path) throws Exception {
        try (FileInputStream fis = new FileInputStream(path.toFile())) {
            XWPFDocument doc = new XWPFDocument(fis);
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("===== " + label + "章节结构 =====");
            System.out.println(root.toTreeString(0));
        }
    }

    private static List<String> getAllParagraphTexts(XWPFDocument doc) {
        List<String> texts = new ArrayList<>();
        for (var para : doc.getParagraphs()) {
            String text = para.getText().trim();
            if (!text.isEmpty()) {
                texts.add(text);
            }
        }
        return texts;
    }

    private static void collectSectionNumbers(SectionNode node, List<String> numbers) {
        if (node.getHeadingLevel() > 0) {
            numbers.add(node.getSectionNumber());
        }
        for (SectionNode child : node.getChildren()) {
            collectSectionNumbers(child, numbers);
        }
    }

    private static void cleanup(Path tempDir) {
        try {
            Files.walk(tempDir).forEach(p -> {
                try { Files.deleteIfExists(p); } catch (Exception ignored) {}
            });
            Files.deleteIfExists(tempDir);
        } catch (Exception ignored) {}
    }
}
