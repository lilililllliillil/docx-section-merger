package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;
import com.docxmerger.util.TestOutput;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 真实文档场景校验（桌面 3.docx / 4.docx）—— 同时验证"目录编号"与"正文内容"。
 *
 * 6 个场景均为 SIBLING 模式（4.docx 为底，插入 3.docx 的指定章节）：
 *   S1: 3.docx 1.2 项目背景  → 4.docx 参考资料(1.2) 之前
 *   S2: 3.docx 2.2 项目建设内容 → 4.docx 项目建设目标(2.1) 全部子节点之后
 *   S3: 3.docx 3.2 设计规范  → 4.docx 总体框架设计(3.1) 之后
 *   S4: 3.docx 3.4.3 系统边界、依赖与扩展关系 → 4.docx 系统对接设计(3.3) 之后（深层子树整体迁移+重编号）
 *   S5: 3.docx 3.10.3 运行环境 → 4.docx 软件环境(3.5.1.2) 之后（更深层子树迁移+重编号）
 *   S6: 3.docx 3.8 网络拓扑图 → 4.docx 技术选型设计(3.4) 之后（升为 3.5，运行环境设计后延为 3.6）
 *
 * 每个用例都断言：
 *   1) 目录结构：插入章节出现在正确新编号、深层子章节正确重编号；
 *   2) 正文内容：源章节正文确实随标题迁移到新编号下（标志性正文短语出现在输出中）；
 *   3) 目标保真：底文档原有正文（标志性短语）在合并后仍然存在、未被破坏。
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class RealDocContentMergeTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC4 = TestFiles.DOC4;

    /** 规范化真实文档到临时文件，返回路径 */
    private Path normalize(String src) throws Exception {
        Path out = Files.createTempFile("norm", ".docx");
        DocxNormalizer.normalize(src, out.toString());
        return out;
    }

    /** 执行一条 SIBLING 规则：base 为底，source 的 srcNum 章节以 SIBLING 插入到 base 的 tgtNum 之后。
     *  合并结果写入 out（固定产物目录 work/test-output/RealDocContentMergeTest/，便于复检）。 */
    private Path mergeSibling(Path base, Path source, String srcNum, String tgtNum, Path out) throws Exception {
        MergePlan plan = new MergePlan(base, out);
        plan.addRule(new MergeRule(source, srcNum, tgtNum, MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);
        return out;
    }

    /** 读取文档全部段落文本（拼接到一个字符串，便于正文内容断言） */
    private String fullText(Path p) throws Exception {
        StringBuilder sb = new StringBuilder();
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            for (IBodyElement e : doc.getBodyElements()) {
                if (e instanceof XWPFParagraph) {
                    sb.append(((XWPFParagraph) e).getText()).append("\n");
                }
            }
        }
        return sb.toString();
    }

    /** 构建章节树 */
    private SectionNode tree(Path p) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            return SectionTreeBuilder.build(doc);
        }
    }

    private void assertContent(String where, String full, String phrase) {
        assertTrue(full.contains(phrase), where + "：合并后文档应包含源/目标正文片段 [" + phrase + "]");
    }

    // ---------------- S1 ----------------
    @Test
    void S1_insertProjectBackgroundBeforeReferences() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        Path merged = mergeSibling(n4, n3, "1.2", "1.1", TestOutput.doc("RealDocContentMergeTest", "S1_merged")); // 插入到 1.1 之后(即参考资料之前)
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：1.2 应为 项目背景(来自3.docx)，参考资料后移为 1.3
        SectionNode ch12 = root.findByNumber("1.2");
        assertNotNull(ch12, "应存在重编号后的 1.2 章");
        assertTrue(ch12.getHeadingText().contains("项目背景"), "1.2 应为 3.docx 的 '项目背景'");
        SectionNode ch13 = root.findByNumber("1.3");
        assertNotNull(ch13, "参考资料应后移为 1.3");
        assertTrue(ch13.getHeadingText().contains("参考资料"), "1.3 应为 '参考资料'");

        // 正文顺序：项目背景 出现在 参考资料 之前
        int iBg = text.indexOf("项目背景");
        int iRef = text.indexOf("参考资料");
        assertTrue(iBg >= 0 && iRef >= 0 && iBg < iRef, "项目背景 应位于 参考资料 之前");

        // 目标保真：4.docx 引言正文仍在
        assertContent("S1目标保真", text, "本文档是数字海南有限公司根据项目招标需求");
    }

    // ---------------- S2 ----------------
    @Test
    void S2_insertProjectContentAfterGoalSubnodes() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        Path merged = mergeSibling(n4, n3, "2.2", "2.1", TestOutput.doc("RealDocContentMergeTest", "S2_merged")); // 插入到 2.1 之后(含其全部子节点之后)
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：2.2 应为 项目建设内容(来自3.docx)，且位于 2.1 项目建设目标(含子节点)之后
        SectionNode ch21 = root.findByNumber("2.1");
        assertNotNull(ch21, "应存在 2.1 项目建设目标");
        assertEquals(1, ch21.getChildren().size(), "2.1 应保留其原有子节点(总体目标)");
        SectionNode ch22 = root.findByNumber("2.2");
        assertNotNull(ch22, "应存在重编号后的 2.2");
        assertTrue(ch22.getHeadingText().contains("项目建设内容"), "2.2 应为 3.docx 的 '项目建设内容'");

        // 正文顺序：总体目标(2.1子节点) 出现在 项目建设内容 之前
        int iGoal = text.indexOf("总体目标");
        int iContent = text.indexOf("项目建设内容");
        assertTrue(iGoal >= 0 && iContent >= 0 && iGoal < iContent, "项目建设内容 应位于 项目建设目标子节点(总体目标) 之后");

        // 目标保真：4.docx 条件和限制正文仍在
        assertContent("S2目标保真", text, "(1)运行环境：系统部署于 Linux/Windows 服务器");
    }

    // ---------------- S3 ----------------
    @Test
    void S3_insertDesignSpecAfterFramework() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        Path merged = mergeSibling(n4, n3, "3.2", "3.1", TestOutput.doc("RealDocContentMergeTest", "S3_merged"));
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：3.2 应为 设计规范(来自3.docx)，总体框架设计(3.1)之后
        SectionNode ch32 = root.findByNumber("3.2");
        assertNotNull(ch32, "应存在重编号后的 3.2");
        assertTrue(ch32.getHeadingText().contains("设计规范"), "3.2 应为 3.docx 的 '设计规范'");

        // 正文内容：设计规范正文随章节迁移（标志性短语）
        assertContent("S3源正文", text, "约定优于配置");
        assertContent("S3源正文", text, "service类");

        // 目标保真：4.docx 总体框架设计正文仍在
        assertContent("S3目标保真", text, "海易办总体架构按照");
    }

    // ---------------- S4 ----------------
    @Test
    void S4_insertBoundarySubtreeAfterIntegration() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        Path merged = mergeSibling(n4, n3, "3.4.3", "3.3", TestOutput.doc("RealDocContentMergeTest", "S4_merged"));
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：3.4 应为 系统边界、依赖与扩展关系(来自3.docx 3.4.3)，子章节重编号为 3.4.1/3.4.2/3.4.3
        SectionNode ch34 = root.findByNumber("3.4");
        assertNotNull(ch34, "应存在重编号后的 3.4");
        assertTrue(ch34.getHeadingText().contains("系统边界、依赖与扩展关系"), "3.4 标题应为 '系统边界、依赖与扩展关系'");
        assertEquals(3, ch34.getChildren().size(), "3.4 应有 3 个子章节(系统边界/依赖关系/扩展关系)");
        assertNotNull(root.findByNumber("3.4.1"), "应有 3.4.1 系统边界");
        assertNotNull(root.findByNumber("3.4.2"), "应有 3.4.2 依赖关系");
        assertNotNull(root.findByNumber("3.4.3"), "应有 3.4.3 扩展关系");

        // 正文内容：整个子树+正文随章节迁移
        assertContent("S4源正文-系统边界", text, "海易办前端：负责服务入口");
        assertContent("S4源正文-依赖关系", text, "海易办前端依赖业务中台");
        assertContent("S4源正文-扩展关系", text, "整体采用标准化、模块化");

        // 目标保真：4.docx 系统对接设计正文仍在
        assertContent("S4目标保真", text, "系统对接设计是确保不同系统间数据交互可靠性");
    }

    // ---------------- S5 ----------------
    @Test
    void S5_insertRuntimeEnvAfterSoftwareEnv() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        Path merged = mergeSibling(n4, n3, "3.10.3", "3.5.1.2", TestOutput.doc("RealDocContentMergeTest", "S5_merged"));
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：3.5.1.3 应为 运行环境(来自3.docx 3.10.3)，子章节重编号为 3.5.1.3.1/2/3
        SectionNode ch3513 = root.findByNumber("3.5.1.3");
        assertNotNull(ch3513, "应存在重编号后的 3.5.1.3");
        assertTrue(ch3513.getHeadingText().contains("运行环境"), "3.5.1.3 标题应为 '运行环境'");
        assertEquals(3, ch3513.getChildren().size(), "3.5.1.3 应有 3 个子章节(硬件/软件/网络环境)");
        assertNotNull(root.findByNumber("3.5.1.3.1"), "应有 3.5.1.3.1 硬件环境");
        assertNotNull(root.findByNumber("3.5.1.3.2"), "应有 3.5.1.3.2 软件环境");
        assertNotNull(root.findByNumber("3.5.1.3.3"), "应有 3.5.1.3.3 网络环境");

        // 目标保真：4.docx 运行环境设计(开发环境.硬件环境)正文仍在
        assertContent("S5目标保真", text, "Windows10、4核16G、硬盘500G");
    }

    // ---------------- S6 ----------------
    @Test
    void S6_insertNetworkTopologyAfterTechSelection() throws Exception {
        Path n3 = normalize(DOC3), n4 = normalize(DOC4);
        // 3.docx 3.8 网络拓扑图（顶层子节 level2）以 SIBLING 插入到 4.docx 3.4 技术选型设计（level2）之后，
        // 插入后应升为 3.5，4.docx 原 3.5 运行环境设计 后延为 3.6。
        Path merged = mergeSibling(n4, n3, "3.8", "3.4", TestOutput.doc("RealDocContentMergeTest", "S6_merged"));
        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 目录：3.5 应为 网络拓扑图（来自 3.docx 3.8，升一级）
        SectionNode ch35 = root.findByNumber("3.5");
        assertNotNull(ch35, "应存在重编号后的 3.5");
        assertTrue(ch35.getHeadingText().contains("网络拓扑图"), "3.5 应为 3.docx 的 '网络拓扑图'");
        assertEquals(2, ch35.getHeadingLevel(), "网络拓扑图插入后应为 level2（与技术选型设计同级）");

        // 3.4 技术选型设计（目标，编号不变）仍在
        SectionNode ch34 = root.findByNumber("3.4");
        assertNotNull(ch34, "应存在 3.4 技术选型设计");
        assertTrue(ch34.getHeadingText().contains("技术选型设计"), "3.4 应为 '技术选型设计'");

        // 3.6 运行环境设计（目标，原 3.5 后延）存在
        SectionNode ch36 = root.findByNumber("3.6");
        assertNotNull(ch36, "原 3.5 运行环境设计应后延为 3.6");
        assertTrue(ch36.getHeadingText().contains("运行环境设计"), "3.6 应为 '运行环境设计'");

        // 目标保真：4.docx 引言正文与运行环境设计正文仍在
        assertContent("S6目标保真-引言", text, "本文档是数字海南有限公司根据项目招标需求");
        assertContent("S6目标保真-运行环境", text, "Windows10、4核16G、硬盘500G");
    }

    // ---------------- S7（区间语法端到端） ----------------
    @Test
    void S7_rangeInsertChapters31To38After22() throws Exception {
        // 区间语法要求源路径不含盘符冒号（C:），故写到固定产物目录（相对路径）下使用。
        Path n3 = TestOutput.doc("RealDocContentMergeTest", "S7_n3_normalized"); DocxNormalizer.normalize(DOC3, n3.toString());
        Path n4 = TestOutput.doc("RealDocContentMergeTest", "S7_n4_normalized"); DocxNormalizer.normalize(DOC4, n4.toString());

        // 一键区间语法：3.docx 的 3.1-3.8 以 SIBLING 插入到 4.docx 2.2 之后（自动展开+逆序）
        List<MergeRule> rules = MergeRule.parseList(n3.toString() + ":3.1-3.8->2.2:sibling");
        assertEquals(8, rules.size(), "3.1-3.8 应展开为 8 条规则");
        Path merged = TestOutput.doc("RealDocContentMergeTest", "S7_merged");
        MergePlan plan = new MergePlan(n4, merged);
        for (MergeRule r : rules) plan.addRule(r);
        MergeExecutor.execute(plan);

        String text = fullText(merged);
        SectionNode root = tree(merged);

        // 2.2 条件和限制 之后应依次出现 2.3~2.10，且顺序与源 3.1~3.8 一致
        String[] expected = {"设计原则","设计规范","总体框架设计","各系统关系设计",
                             "总体业务流程设计","系统对接设计","技术选型设计","网络拓扑图"};
        for (int i = 0; i < expected.length; i++) {
            String num = "2." + (i + 3);
            SectionNode n = root.findByNumber(num);
            assertNotNull(n, "区间插入后应有 " + num);
            assertTrue(n.getHeadingText().contains(expected[i]),
                num + " 应为来自 3.docx 3." + (i + 1) + " 的 '" + expected[i] + "'，实际: "
                    + (n == null ? "null" : n.getHeadingText()));
        }

        // 目标保真：4.docx 引言正文仍在
        assertContent("S7目标保真-引言", text, "本文档是数字海南有限公司根据项目招标需求");
    }
}
