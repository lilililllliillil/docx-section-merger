package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.merger.MergeExecutor;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/**
 * 合并验证工具 - 验证3.docx和4.docx的章节提取与合并功能
 */
public class MergeVerification {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC4 = TestFiles.DOC4;
    private static final String MERGED_OUTPUT = TestFiles.output("merged_output.docx").toString();

    public static void main(String[] args) throws Exception {
        System.out.println("==============================================");
        System.out.println("       DOCX 章节合并功能验证报告");
        System.out.println("==============================================");
        System.out.println();

        boolean allPassed = true;

        allPassed &= test1_listSections3();
        allPassed &= test2_listSections4();
        allPassed &= test3_compareSections();
        allPassed &= test4_dryRunMerge();
        allPassed &= test5_realMerge();

        System.out.println();
        System.out.println("==============================================");
        if (allPassed) {
            System.out.println("       所有测试通过！");
        } else {
            System.out.println("       部分测试失败，请查看上方详情。");
        }
        System.out.println("==============================================");
    }

    /**
     * 测试1: 验证3.docx能正确列出章节结构
     */
    private static boolean test1_listSections3() throws Exception {
        System.out.println("【测试1】验证 3.docx 章节结构提取");
        System.out.println("----------------------------------------------");
        try {
            if (!Files.exists(Path.of(DOC3))) {
                System.out.println("  [失败] 3.docx 文件不存在");
                return false;
            }

            try (FileInputStream fis = new FileInputStream(DOC3);
                 XWPFDocument doc = new XWPFDocument(fis)) {
                SectionNode root = SectionTreeBuilder.build(doc);
                if (root == null || root.getChildren().isEmpty()) {
                    System.out.println("  [失败] 未识别到任何章节");
                    return false;
                }
                System.out.println("  [通过] 成功识别 " + root.getChildren().size() + " 个一级章节");
                for (SectionNode child : root.getChildren()) {
                    System.out.println("    - " + child.getSectionNumber() + ": " + child.getHeadingText());
                }
                return true;
            }
        } catch (Exception e) {
            System.out.println("  [失败] " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }

    /**
     * 测试2: 验证4.docx能正确列出章节结构
     */
    private static boolean test2_listSections4() throws Exception {
        System.out.println();
        System.out.println("【测试2】验证 4.docx 章节结构提取");
        System.out.println("----------------------------------------------");
        try {
            if (!Files.exists(Path.of(DOC4))) {
                System.out.println("  [失败] 4.docx 文件不存在");
                return false;
            }

            try (FileInputStream fis = new FileInputStream(DOC4);
                 XWPFDocument doc = new XWPFDocument(fis)) {
                SectionNode root = SectionTreeBuilder.build(doc);
                if (root == null || root.getChildren().isEmpty()) {
                    System.out.println("  [失败] 未识别到任何章节");
                    return false;
                }
                System.out.println("  [通过] 成功识别 " + root.getChildren().size() + " 个一级章节");
                for (SectionNode child : root.getChildren()) {
                    System.out.println("    - " + child.getSectionNumber() + ": " + child.getHeadingText());
                }
                return true;
            }
        } catch (Exception e) {
            System.out.println("  [失败] " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }

    /**
     * 测试3: 比较两个文件的章节结构
     */
    private static boolean test3_compareSections() throws Exception {
        System.out.println();
        System.out.println("【测试3】比较 3.docx 和 4.docx 的章节结构");
        System.out.println("----------------------------------------------");
        try (FileInputStream fis3 = new FileInputStream(DOC3);
             FileInputStream fis4 = new FileInputStream(DOC4)) {

            XWPFDocument doc3 = new XWPFDocument(fis3);
            XWPFDocument doc4 = new XWPFDocument(fis4);

            SectionNode root3 = SectionTreeBuilder.build(doc3);
            SectionNode root4 = SectionTreeBuilder.build(doc4);

            int children3 = root3.getChildren().size();
            int children4 = root4.getChildren().size();

            System.out.println("  3.docx 一级章节数: " + children3);
            System.out.println("  4.docx 一级章节数: " + children4);

            if (children3 == children4) {
                System.out.println("  [通过] 两个文件章节数量一致（" + children3 + "个一级章节）");
            } else {
                System.out.println("  [警告] 两个文件章节数量不一致");
            }

            // 列出章节对比
            System.out.println("  3.docx 章节列表:");
            for (SectionNode child : root3.getChildren()) {
                System.out.println("    " + child.getSectionNumber() + ": " + child.getHeadingText());
            }
            System.out.println("  4.docx 章节列表:");
            for (SectionNode child : root4.getChildren()) {
                System.out.println("    " + child.getSectionNumber() + ": " + child.getHeadingText());
            }

            return children3 > 0 && children4 > 0;
        } catch (Exception e) {
            System.out.println("  [失败] " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }

    /**
     * 测试4: 验证合并执行（dry-run模式）
     */
    private static boolean test4_dryRunMerge() throws Exception {
        System.out.println();
        System.out.println("【测试4】合并 dry-run 测试");
        System.out.println("----------------------------------------------");
        try {
            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC4));
            plan.setOutputFile(Path.of(MERGED_OUTPUT));
            plan.setDryRun(true);

            // 选择源章节 1.1（第一章下的第一个子章节）合并到目标章节 4.1
            MergeRule rule = new MergeRule(Path.of(DOC3), "1.1", "4.1");
            plan.addRule(rule);

            MergeExecutor.execute(plan);

            System.out.println("  [通过] Dry-run 合并成功执行");
            System.out.println("    源文件: " + DOC3);
            System.out.println("    目标文件: " + DOC4);
            System.out.println("    合并规则: 1.1 -> 4.1");
            return true;
        } catch (Exception e) {
            System.out.println("  [失败] " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }

    /**
     * 测试5: 实际执行合并操作
     */
    private static boolean test5_realMerge() throws Exception {
        System.out.println();
        System.out.println("【测试5】实际合并测试");
        System.out.println("----------------------------------------------");
        try {
            java.nio.file.Path outputPath = java.nio.file.Path.of(MERGED_OUTPUT);
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC4));
            plan.setOutputFile(outputPath);

            // 选择源章节 1.1 合并到目标章节 4.1
            MergeRule rule = new MergeRule(Path.of(DOC3), "1.1", "4.1");
            plan.addRule(rule);

            MergeExecutor.execute(plan);

            if (Files.exists(outputPath)) {
                long size = Files.size(outputPath);
                System.out.println("  [通过] 合并成功！输出文件: " + MERGED_OUTPUT);
                System.out.println("    文件大小: " + size + " 字节");
                return true;
            } else {
                System.out.println("  [失败] 输出文件未生成");
                return false;
            }
        } catch (Exception e) {
            System.out.println("  [失败] " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }
}
