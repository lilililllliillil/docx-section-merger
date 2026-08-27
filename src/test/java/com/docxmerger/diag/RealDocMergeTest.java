package com.docxmerger.diag;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;

/**
 * 真实文档合并测试 - 基于 3.docx 和 4.docx 执行7个测试用例
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class RealDocMergeTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC4 = TestFiles.DOC4;
    private static final String OUTPUT_DIR = TestFiles.outputDir().toString() + "\\";

    private static final List<TestResult> results = new ArrayList<>();

    public static void main(String[] args) throws Exception {
        System.out.println("==============================================");
        System.out.println("       真实文档合并测试 - 7个用例");
        System.out.println("==============================================");
        System.out.println("源文档: " + DOC4);
        System.out.println("目标文档: " + DOC3);
        System.out.println("输出目录: " + OUTPUT_DIR);
        System.out.println();

        // 确保输出目录存在
        Files.createDirectories(Path.of(OUTPUT_DIR));

        // 执行7个测试用例
        testCase01();
        testCase02();
        testCase03();
        testCase04();
        testCase05();
        testCase06();
        testCase07();

        // 生成测试报告
        generateReport();

        System.out.println();
        System.out.println("==============================================");
        int passed = (int) results.stream().filter(r -> r.passed).count();
        int failed = results.size() - passed;
        System.out.println("测试完成: " + passed + " 通过, " + failed + " 失败");
        System.out.println("==============================================");
    }

    // ============ 用例1: 子目录模式 - H2插入到H1下 ============
    private static void testCase01() throws Exception {
        String caseName = "TC01_child_h2_to_h1";
        System.out.println("【用例1】子目录模式: 4.docx的2.2 -> 3.docx的3 (CHILD)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            // 执行合并
            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "2.2", "3", MergeRule.InsertMode.CHILD));
            MergeExecutor.execute(plan);

            // 验证输出文档
            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: 3 有11个子节点
                SectionNode node3 = root.findByNumber("3");
                assertCondition(result, node3 != null, "找到节点 '3'");
                assertCondition(result, node3.getChildren().size() == 11,
                    "'3' 应有11个子节点，实际 " + node3.getChildren().size());

                // 验证2: 新增节点标题为"项目建设内容"
                SectionNode node3_11 = root.findByNumber("3.11");
                assertCondition(result, node3_11 != null, "找到新增节点 '3.11'");
                if (node3_11 != null) {
                    assertCondition(result, node3_11.getHeadingText().contains("项目建设内容"),
                        "3.11 标题包含'项目建设内容': " + node3_11.getHeadingText());
                }

                // 验证3: 原3.1~3.10编号不变
                for (int i = 1; i <= 10; i++) {
                    SectionNode child = root.findByNumber("3." + i);
                    assertCondition(result, child != null, "找到节点 '3." + i + "'");
                }

                // 验证4: 正文内容来自源文档
                if (node3_11 != null) {
                    String sourceBody = getSourceBody("2.2");
                    String outputBody = extractBodyText(node3_11);
                    assertCondition(result, outputBody.equals(sourceBody),
                        "3.11 正文与源文档2.2一致");
                }
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例2: 同级目录模式 - H2插入到H2同级后面 ============
    private static void testCase02() throws Exception {
        String caseName = "TC02_sibling_h2_to_h2";
        System.out.println("【用例2】同级目录模式: 4.docx的1.2 -> 3.docx的1.3 (SIBLING)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "1.2", "1.3", MergeRule.InsertMode.SIBLING));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: "1" 有6个子节点
                SectionNode node1 = root.findByNumber("1");
                assertCondition(result, node1 != null, "找到节点 '1'");
                assertCondition(result, node1.getChildren().size() == 6,
                    "'1' 应有6个子节点，实际 " + node1.getChildren().size());

                // 验证2: 1.4 是新插入的"项目背景"
                SectionNode node1_4 = root.findByNumber("1.4");
                assertCondition(result, node1_4 != null, "找到新增节点 '1.4'");
                if (node1_4 != null) {
                    assertCondition(result, node1_4.getHeadingText().contains("项目背景"),
                        "1.4 标题包含'项目背景': " + node1_4.getHeadingText());
                }

                // 验证3: 原1.4变为1.5
                SectionNode node1_5 = root.findByNumber("1.5");
                assertCondition(result, node1_5 != null, "找到节点 '1.5'");
                if (node1_5 != null) {
                    assertCondition(result, node1_5.getHeadingText().contains("参考资料"),
                        "1.5 标题包含'参考资料': " + node1_5.getHeadingText());
                }

                // 验证4: 原1.5变为1.6
                SectionNode node1_6 = root.findByNumber("1.6");
                assertCondition(result, node1_6 != null, "找到节点 '1.6'");
                if (node1_6 != null) {
                    assertCondition(result, node1_6.getHeadingText().contains("术语和定义"),
                        "1.6 标题包含'术语和定义': " + node1_6.getHeadingText());
                }
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例3: 子目录模式 - H3插入到H2下(带H4子树) ============
    private static void testCase03() throws Exception {
        String caseName = "TC03_child_h3_with_subtree";
        System.out.println("【用例3】子目录模式: 4.docx的3.10.1 -> 3.docx的3.4 (CHILD)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "3.10.1", "3.4", MergeRule.InsertMode.CHILD));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: 3.4 有4个子节点
                SectionNode node3_4 = root.findByNumber("3.4");
                assertCondition(result, node3_4 != null, "找到节点 '3.4'");
                assertCondition(result, node3_4.getChildren().size() == 4,
                    "'3.4' 应有4个子节点，实际 " + node3_4.getChildren().size());

                // 验证2: 新增节点3.4.4标题为"开发环境"
                SectionNode node3_4_4 = root.findByNumber("3.4.4");
                assertCondition(result, node3_4_4 != null, "找到新增节点 '3.4.4'");
                if (node3_4_4 != null) {
                    assertCondition(result, node3_4_4.getHeadingText().contains("开发环境"),
                        "3.4.4 标题包含'开发环境': " + node3_4_4.getHeadingText());
                    // 验证子节点
                    assertCondition(result, node3_4_4.getChildren().size() == 3,
                        "3.4.4 应有3个H4子节点，实际 " + node3_4_4.getChildren().size());
                }

                // 验证3: 子节点编号正确
                SectionNode node3_4_4_1 = root.findByNumber("3.4.4.1");
                SectionNode node3_4_4_2 = root.findByNumber("3.4.4.2");
                SectionNode node3_4_4_3 = root.findByNumber("3.4.4.3");
                assertCondition(result, node3_4_4_1 != null, "找到节点 '3.4.4.1'");
                assertCondition(result, node3_4_4_2 != null, "找到节点 '3.4.4.2'");
                assertCondition(result, node3_4_4_3 != null, "找到节点 '3.4.4.3'");

                if (node3_4_4_1 != null) {
                    assertCondition(result, node3_4_4_1.getHeadingText().contains("硬件环境"),
                        "3.4.4.1 标题包含'硬件环境'");
                }
                if (node3_4_4_2 != null) {
                    assertCondition(result, node3_4_4_2.getHeadingText().contains("软件环境"),
                        "3.4.4.2 标题包含'软件环境'");
                }
                if (node3_4_4_3 != null) {
                    assertCondition(result, node3_4_4_3.getHeadingText().contains("网络环境"),
                        "3.4.4.3 标题包含'网络环境'");
                }
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例4: 同级目录模式 - H3插入到H3同级后面(带H4子树) ============
    private static void testCase04() throws Exception {
        String caseName = "TC04_sibling_h3_with_subtree";
        System.out.println("【用例4】同级目录模式: 4.docx的3.10.2 -> 3.docx的3.10.2 (SIBLING)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "3.10.2", "3.10.2", MergeRule.InsertMode.SIBLING));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: 3.10 有4个H3子节点
                SectionNode node3_10 = root.findByNumber("3.10");
                assertCondition(result, node3_10 != null, "找到节点 '3.10'");
                assertCondition(result, node3_10.getChildren().size() == 4,
                    "'3.10' 应有4个H3子节点，实际 " + node3_10.getChildren().size());

                // 验证2: 新增的3.10.3是"测试环境"
                SectionNode node3_10_3 = root.findByNumber("3.10.3");
                assertCondition(result, node3_10_3 != null, "找到新增节点 '3.10.3'");
                if (node3_10_3 != null) {
                    assertCondition(result, node3_10_3.getHeadingText().contains("测试环境"),
                        "3.10.3 标题包含'测试环境': " + node3_10_3.getHeadingText());
                    assertCondition(result, node3_10_3.getChildren().size() == 3,
                        "3.10.3 应有3个H4子节点");
                }

                // 验证3: 原3.10.3变为3.10.4("运行环境")
                SectionNode node3_10_4 = root.findByNumber("3.10.4");
                assertCondition(result, node3_10_4 != null, "找到节点 '3.10.4'");
                if (node3_10_4 != null) {
                    assertCondition(result, node3_10_4.getHeadingText().contains("运行环境"),
                        "3.10.4 标题包含'运行环境': " + node3_10_4.getHeadingText());
                    assertCondition(result, node3_10_4.getChildren().size() == 3,
                        "3.10.4 应有3个H4子节点");
                }

                // 验证4: 检查3.10.4.1等子节点编号
                SectionNode node3_10_4_1 = root.findByNumber("3.10.4.1");
                assertCondition(result, node3_10_4_1 != null, "找到节点 '3.10.4.1'");
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例5: 子目录模式 - 插入到无子节点的空父节点 ============
    private static void testCase05() throws Exception {
        String caseName = "TC05_child_to_empty_parent";
        System.out.println("【用例5】子目录模式: 4.docx的1.1 -> 3.docx的3.1 (CHILD, 空父节点)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "1.1", "3.1", MergeRule.InsertMode.CHILD));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: 3.1 有1个子节点
                SectionNode node3_1 = root.findByNumber("3.1");
                assertCondition(result, node3_1 != null, "找到节点 '3.1'");
                assertCondition(result, node3_1.getChildren().size() == 1,
                    "'3.1' 应有1个子节点，实际 " + node3_1.getChildren().size());

                // 验证2: 新增3.1.1标题为"编写目的"
                SectionNode node3_1_1 = root.findByNumber("3.1.1");
                assertCondition(result, node3_1_1 != null, "找到新增节点 '3.1.1'");
                if (node3_1_1 != null) {
                    assertCondition(result, node3_1_1.getHeadingText().contains("编写目的"),
                        "3.1.1 标题包含'编写目的': " + node3_1_1.getHeadingText());
                }

                // 验证3: 3.1本身的正文内容不变
                assertCondition(result, extractBodyText(node3_1).equals(getSourceBodyFromDoc3("3.1")),
                    "3.1 正文内容未改变");
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例6: 同级目录模式 - 插入到末尾 ============
    private static void testCase06() throws Exception {
        String caseName = "TC06_sibling_at_end";
        System.out.println("【用例6】同级目录模式: 4.docx的2.3 -> 3.docx的2.3 (SIBLING, 末尾)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "2.3", "2.3", MergeRule.InsertMode.SIBLING));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: "2" 有4个H2子节点
                SectionNode node2 = root.findByNumber("2");
                assertCondition(result, node2 != null, "找到节点 '2'");
                assertCondition(result, node2.getChildren().size() == 4,
                    "'2' 应有4个H2子节点，实际 " + node2.getChildren().size());

                // 验证2: 新增2.4标题为"条件和限制"
                SectionNode node2_4 = root.findByNumber("2.4");
                assertCondition(result, node2_4 != null, "找到新增节点 '2.4'");
                if (node2_4 != null) {
                    assertCondition(result, node2_4.getHeadingText().contains("条件和限制"),
                        "2.4 标题包含'条件和限制': " + node2_4.getHeadingText());
                }

                // 验证3: 2.4是最后一个H2子节点
                if (node2 != null) {
                    SectionNode lastChild = node2.getChildren().get(node2.getChildren().size() - 1);
                    assertCondition(result, lastChild.getHeadingText().contains("条件和限制"),
                        "2的最后一个子节点是'条件和限制'");
                }

                // 验证4: 3不受影响
                SectionNode node3 = root.findByNumber("3");
                assertCondition(result, node3 != null, "找到节点 '3'");
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 用例7: 同级目录模式 - H1级别(顶级目录后移) ============
    private static void testCase07() throws Exception {
        String caseName = "TC07_sibling_h1_level";
        System.out.println("【用例7】同级目录模式: 4.docx的2 -> 3.docx的1 (SIBLING, H1级别)");
        System.out.println("  输出: " + caseName + ".docx");

        TestResult result = new TestResult(caseName);
        try {
            Path outputPath = Path.of(OUTPUT_DIR + caseName + ".docx");
            Files.deleteIfExists(outputPath);

            MergePlan plan = new MergePlan();
            plan.setTargetFile(Path.of(DOC3));
            plan.setOutputFile(outputPath);
            plan.addRule(new MergeRule(Path.of(DOC4), "2", "1", MergeRule.InsertMode.SIBLING));
            MergeExecutor.execute(plan);

            try (FileInputStream fis = new FileInputStream(outputPath.toFile())) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);

                // 验证1: 有4个H1节点
                assertCondition(result, root.getChildren().size() == 4,
                    "应有4个H1节点，实际 " + root.getChildren().size());

                // 验证2: 新增的2是"任务综述"
                SectionNode node2 = root.findByNumber("2");
                assertCondition(result, node2 != null, "找到新增节点 '2'");
                if (node2 != null) {
                    assertCondition(result, node2.getHeadingText().contains("任务综述"),
                        "2 标题包含'任务综述': " + node2.getHeadingText());
                    // 验证子树完整
                    assertCondition(result, node2.getChildren().size() == 3,
                        "2 应有3个H2子节点，实际 " + node2.getChildren().size());
                }

                // 验证3: 原B的2变为3
                SectionNode node3 = root.findByNumber("3");
                assertCondition(result, node3 != null, "找到节点 '3'");
                if (node3 != null) {
                    assertCondition(result, node3.getHeadingText().contains("任务综述"),
                        "3 标题包含'任务综述': " + node3.getHeadingText());
                }

                // 验证4: 原B的3变为4
                SectionNode node4 = root.findByNumber("4");
                assertCondition(result, node4 != null, "找到节点 '4'");
                if (node4 != null) {
                    assertCondition(result, node4.getHeadingText().contains("总体设计"),
                        "4 标题包含'总体设计': " + node4.getHeadingText());
                }
            }
        } catch (Exception e) {
            result.addFailure("异常: " + e.getMessage());
            e.printStackTrace();
        }
        results.add(result);
        System.out.println("  " + (result.passed ? "通过" : "失败") + " - " + result.getSummary());
        System.out.println();
    }

    // ============ 辅助方法 ============

    /**
     * 从源文档(4.docx)获取指定章节的正文文本
     */
    private static String getSourceBody(String sectionNumber) throws Exception {
        try (FileInputStream fis = new FileInputStream(DOC4);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node = root.findByNumber(sectionNumber);
            if (node == null) return "";
            return extractBodyText(node);
        }
    }

    /**
     * 从目标文档(3.docx)获取指定章节的正文文本
     */
    private static String getSourceBodyFromDoc3(String sectionNumber) throws Exception {
        try (FileInputStream fis = new FileInputStream(DOC3);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node = root.findByNumber(sectionNumber);
            if (node == null) return "";
            return extractBodyText(node);
        }
    }

    /**
     * 提取节点的正文文本（直接body元素中的段落文本）
     */
    private static String extractBodyText(SectionNode node) {
        if (node == null) return "";
        StringBuilder sb = new StringBuilder();
        for (IBodyElement element : node.getDirectBodyElements()) {
            if (element instanceof XWPFParagraph) {
                String text = ((XWPFParagraph) element).getText().trim();
                if (!text.isEmpty()) {
                    if (sb.length() > 0) sb.append("\n");
                    sb.append(text);
                }
            }
        }
        return sb.toString();
    }

    private static void assertCondition(TestResult result, boolean condition, String message) {
        if (condition) {
            result.addPass(message);
        } else {
            result.addFailure(message);
        }
    }

    // ============ 测试报告生成 ============

    private static void generateReport() throws Exception {
        StringBuilder report = new StringBuilder();
        report.append("# DOCX章节合并测试报告\n\n");
        report.append("测试时间: ").append(java.time.LocalDateTime.now()).append("\n\n");
        report.append("## 测试概述\n\n");
        report.append("- 源文档: ").append(DOC4).append("\n");
        report.append("- 目标文档: ").append(DOC3).append("\n");
        report.append("- 输出目录: ").append(OUTPUT_DIR).append("\n");
        report.append("- 测试用例数: ").append(results.size()).append("\n\n");

        int passed = (int) results.stream().filter(r -> r.passed).count();
        int failed = results.size() - passed;
        report.append("## 测试结果汇总\n\n");
        report.append("| 结果 | 数量 |\n");
        report.append("|------|------|\n");
        report.append("| 通过 | ").append(passed).append(" |\n");
        report.append("| 失败 | ").append(failed).append(" |\n\n");

        report.append("## 详细结果\n\n");
        for (TestResult result : results) {
            report.append("### ").append(result.name).append("\n\n");
            report.append("- 状态: ").append(result.passed ? "通过" : "失败").append("\n");
            report.append("- 通过项: ").append(result.passCount).append("\n");
            report.append("- 失败项: ").append(result.failCount).append("\n\n");

            if (!result.failures.isEmpty()) {
                report.append("**失败详情:**\n\n");
                for (String failure : result.failures) {
                    report.append("- ").append(failure).append("\n");
                }
                report.append("\n");
            }
        }

        Path reportPath = Path.of(OUTPUT_DIR + "test_report.md");
        try (FileOutputStream fos = new FileOutputStream(reportPath.toFile())) {
            fos.write(report.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8));
        }
        System.out.println("测试报告已生成: " + reportPath);
    }

    // ============ 测试结果类 ============
    static class TestResult {
        String name;
        boolean passed = true;
        int passCount = 0;
        int failCount = 0;
        List<String> failures = new ArrayList<>();
        List<String> passes = new ArrayList<>();

        TestResult(String name) {
            this.name = name;
        }

        void addPass(String message) {
            passCount++;
            passes.add(message);
        }

        void addFailure(String message) {
            failCount++;
            failures.add(message);
            passed = false;
        }

        String getSummary() {
            return passCount + " 通过, " + failCount + " 失败";
        }
    }
}
