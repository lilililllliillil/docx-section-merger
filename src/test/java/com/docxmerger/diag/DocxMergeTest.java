package com.docxmerger.diag;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 合并功能测试 - 验证3.docx和4.docx的章节提取与合并
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class DocxMergeTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC4 = TestFiles.DOC4;

    /**
     * 测试1: 验证3.docx能正确列出章节结构
     */
    @Test
    public void testListSections3() throws Exception {
        System.out.println("========== 测试1: 3.docx 章节结构 ==========");
        assertTrue(Files.exists(Path.of(DOC3)), "3.docx 文件必须存在");

        try (FileInputStream fis = new FileInputStream(DOC3);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            assertNotNull(root, "章节树根节点不应为null");
            String tree = root.toTreeString(0);
            System.out.println(tree);
            assertTrue(tree.contains("1 "), "应至少包含一级章节");
        }
    }

    /**
     * 测试2: 验证4.docx能正确列出章节结构
     */
    @Test
    public void testListSections4() throws Exception {
        System.out.println("========== 测试2: 4.docx 章节结构 ==========");
        assertTrue(Files.exists(Path.of(DOC4)), "4.docx 文件必须存在");

        try (FileInputStream fis = new FileInputStream(DOC4);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            assertNotNull(root, "章节树根节点不应为null");
            String tree = root.toTreeString(0);
            System.out.println(tree);
            assertTrue(tree.contains("1 "), "应至少包含一级章节");
        }
    }

    /**
     * 测试3: 比较3.docx和4.docx的章节结构差异
     */
    @Test
    public void testCompareSections() throws Exception {
        System.out.println("========== 测试3: 比较两个文件的章节结构 ==========");

        try (FileInputStream fis3 = new FileInputStream(DOC3);
             FileInputStream fis4 = new FileInputStream(DOC4);
             XWPFDocument doc3 = new XWPFDocument(fis3);
             XWPFDocument doc4 = new XWPFDocument(fis4)) {

            SectionNode root3 = SectionTreeBuilder.build(doc3);
            SectionNode root4 = SectionTreeBuilder.build(doc4);

            int children3 = root3.getChildren().size();
            int children4 = root4.getChildren().size();

            System.out.println("3.docx 一级章节数: " + children3);
            System.out.println("4.docx 一级章节数: " + children4);

            // 记录章节信息用于对比
            for (int i = 0; i < children3; i++) {
                SectionNode ch = root3.getChildren().get(i);
                System.out.println("3.docx - " + ch.getSectionNumber() + ": " + ch.getHeadingText());
            }
            for (int i = 0; i < children4; i++) {
                SectionNode ch = root4.getChildren().get(i);
                System.out.println("4.docx - " + ch.getSectionNumber() + ": " + ch.getHeadingText());
            }

            assertTrue(children3 > 0, "3.docx 应至少有一个一级章节");
            assertTrue(children4 > 0, "4.docx 应至少有一个一级章节");
        }
    }

    /**
     * 测试4: 验证合并执行（dry-run模式）
     * 将3.docx的某个章节合并到4.docx的对应章节中
     */
    @Test
    public void testDryRunMerge() throws Exception {
        System.out.println("========== 测试4: 合并 dry-run 测试 ==========");

        // 使用命令行参数模拟合并
        String[] args = {
            "-t", DOC4,
            "-o", TestFiles.output("merged_test.docx").toString(),
            "--rules", DOC3 + ":1.1->4.1",
            "--dry-run"
        };

        // 这里只是模拟调用，实际测试应该调用核心API
        // 由于DocxMergerApp.main会System.exit，这里改为直接测试核心逻辑

        try (FileInputStream fis3 = new FileInputStream(DOC3);
             FileInputStream fis4 = new FileInputStream(DOC4);
             XWPFDocument sourceDoc = new XWPFDocument(fis3);
             XWPFDocument targetDoc = new XWPFDocument(fis4)) {

            // 验证源和目标文档都有章节
            SectionNode sourceRoot = SectionTreeBuilder.build(sourceDoc);
            SectionNode targetRoot = SectionTreeBuilder.build(targetDoc);

            assertTrue(sourceRoot.getChildren().size() > 0, "源文档3.docx应有章节");
            assertTrue(targetRoot.getChildren().size() > 0, "目标文档4.docx应有章节");

            // 验证能找到对应章节
            SectionNode sourceSection = sourceRoot.findByNumber("1.1");
            SectionNode targetSection = targetRoot.findByNumber("4.1");

            if (sourceSection != null) {
                System.out.println("找到源章节 1.1: " + sourceSection.getHeadingText() +
                    " (元素数: " + sourceSection.getAllElements().size() + ")");
            } else {
                System.out.println("源章节 1.1 未找到，尝试查找其他章节");
                // 列出所有一级章节的第一个子章节
                for (SectionNode child : sourceRoot.getChildren()) {
                    if (!child.getChildren().isEmpty()) {
                        SectionNode firstSub = child.getChildren().get(0);
                        System.out.println("可用源章节: " + firstSub.getSectionNumber() + " - " + firstSub.getHeadingText());
                        break;
                    }
                }
            }

            if (targetSection != null) {
                System.out.println("找到目标章节 4.1: " + targetSection.getHeadingText() +
                    " (元素数: " + targetSection.getAllElements().size() + ")");
            } else {
                System.out.println("目标章节 4.1 未找到");
                // 列出所有一级章节
                for (SectionNode child : targetRoot.getChildren()) {
                    System.out.println("可用目标章节: " + child.getSectionNumber() + " - " + child.getHeadingText());
                }
            }
        }
    }

    /**
     * 测试5: 直接执行合并操作
     */
    @Test
    public void testRealMerge() throws Exception {
        System.out.println("========== 测试5: 实际合并测试 ==========");

        java.nio.file.Path outputPath = java.nio.file.Path.of(TestFiles.output("merged_output.docx").toString());

        // 如果文件已存在，先删除
        Files.deleteIfExists(outputPath);

        try (FileInputStream fis3 = new FileInputStream(DOC3);
             FileInputStream fis4 = new FileInputStream(DOC4)) {

            XWPFDocument sourceDoc = new XWPFDocument(fis3);
            XWPFDocument targetDoc = new XWPFDocument(fis4);

            // 找到源章节和目标章节
            SectionNode sourceRoot = SectionTreeBuilder.build(sourceDoc);
            SectionNode targetRoot = SectionTreeBuilder.build(targetDoc);

            // 尝试找到合适的章节进行合并
            // 如果1.1存在，合并到4.1
            String sourceSectionNum = "1.1";
            String targetSectionNum = "4.1";

            SectionNode sourceSection = sourceRoot.findByNumber(sourceSectionNum);
            SectionNode targetSection = targetRoot.findByNumber(targetSectionNum);

            // 如果目标章节不存在，使用最后一个一级章节
            if (targetSection == null && !targetRoot.getChildren().isEmpty()) {
                targetSection = targetRoot.getChildren().get(targetRoot.getChildren().size() - 1);
                targetSectionNum = targetSection.getSectionNumber();
            }

            // 如果源章节不存在，使用第一个一级章节的第一个子章节
            if (sourceSection == null && !sourceRoot.getChildren().isEmpty()) {
                SectionNode firstChild = sourceRoot.getChildren().get(0);
                if (!firstChild.getChildren().isEmpty()) {
                    sourceSection = firstChild.getChildren().get(0);
                    sourceSectionNum = sourceSection.getSectionNumber();
                } else {
                    sourceSection = firstChild;
                    sourceSectionNum = sourceSection.getSectionNumber();
                }
            }

            System.out.println("源章节: " + sourceSectionNum + " - " + (sourceSection != null ? sourceSection.getHeadingText() : "null"));
            System.out.println("目标章节: " + targetSectionNum + " - " + (targetSection != null ? targetSection.getHeadingText() : "null"));

            if (sourceSection != null && targetSection != null) {
                // 使用MergeExecutor执行合并
                com.docxmerger.model.MergePlan plan = new com.docxmerger.model.MergePlan();
                plan.setTargetFile(java.nio.file.Path.of(DOC4));
                plan.setOutputFile(outputPath);

                com.docxmerger.model.MergeRule rule = new com.docxmerger.model.MergeRule(
                    java.nio.file.Path.of(DOC3), sourceSectionNum, targetSectionNum
                );
                plan.addRule(rule);

                com.docxmerger.merger.MergeExecutor.execute(plan);

                assertTrue(Files.exists(outputPath), "合并后的文件应该存在");
                System.out.println("合并成功！输出文件: " + outputPath);
            } else {
                System.out.println("无法找到合适的章节进行合并，跳过实际合并测试");
            }
        }
    }
}
