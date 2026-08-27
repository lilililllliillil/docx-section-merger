package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.concurrent.TimeUnit;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 同级合并（SIBLING）回归：3.docx 的 3.10 章节以 SIBLING 模式合并到 2.docx 的 3.1 服务端同级。
 *
 * <p>用户原始缺陷（开启合并前预检 / lint 时暴露）：
 *  1. 只有 3.10.1（开发环境）被合并，3.10.2（测试环境）与 3.10.3（运行环境）全部丢失；
 *  2. 合并后后续目录标号未重新编号。
 *
 * <p>根因：流式 lint 把“被定位章节自身的标题”也误判为误标正文标题并降级 outlineLvl=9，
 * 导致整棵子树失去父章节而塌缩——其余子章节沦为兄弟甚至丢失。修复：被定位章节自身的标题
 * 段落不参与降级（见 StreamingSourceExtractor.captureFragments 中的
 * {@code bodyIndex != node.startIndex} 守卫）。</p>
 *
 * <p>本用例以 lint 开启（缺陷触发条件）验证：3.10 整棵子树（含 开发/测试/运行环境）完整并入，
 * reroot 为 3.2 及其子孙 3.2.1/3.2.2/3.2.3，且 2.docx 原有 3.2/3.3/3.4 顺次后移为 3.3/3.4/3.5。</p>
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class SiblingMerge310SubtreeTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC2 = TestFiles.DOC2;

    @BeforeAll
    static void setupPoi() {
        // 大文档：放宽 Zip bomb 守卫以免解析被拒
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    private static SectionNode tree(Path p) throws Exception {
        try (FileInputStream fis = new FileInputStream(p.toFile());
             XWPFDocument doc = new XWPFDocument(fis)) {
            return SectionTreeBuilder.build(doc);
        }
    }

    @Test
    @DisplayName("SIBLING 合并 3.10→3.1（lint 开启）：整棵 3.10 子树完整并入，原兄弟顺次后移")
    @Timeout(value = 10, unit = TimeUnit.MINUTES)
    void merge310SiblingKeepsFullSubtreeAndRenumbers() throws Exception {
        Path src = Path.of(DOC3);
        Path tgt = Path.of(DOC2);
        assertTrue(Files.isRegularFile(src), "需要桌面 3.docx 源文件: " + src);
        assertTrue(Files.isRegularFile(tgt), "需要桌面 2.docx 目标文件: " + tgt);

        // 前置校验：2.docx 顶层章节 3 与目标章节 3.1（服务端）应存在
        SectionNode r2Before = tree(tgt);
        assertNotNull(r2Before.findByNumber("3"), "2.docx 应存在顶层章节 3");
        assertNotNull(r2Before.findByNumber("3.1"), "2.docx 应存在目标章节 3.1（服务端）");

        Path out = Files.createTempFile("sib-310-merge", ".docx");
        MergePlan plan = new MergePlan(tgt, out);
        plan.setLintBeforeMerge(true); // 缺陷触发条件：开启合并前预检
        plan.addRule(new MergeRule(src, "3.10", "3.1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        SectionNode rout = tree(out);

        // (1) 目标章节 3.1 仍保号（保原号 + SIBLING 不动目标）
        assertNotNull(rout.findByNumber("3.1"), "合并后目标章节 3.1 必须仍存在（保原号）");

        // (2) 3.10 整棵子树作为 3.1 的同级兄弟并入，reroot 为 3.2
        SectionNode n32 = rout.findByNumber("3.2");
        assertNotNull(n32, "合并后 3.10 子树应 reroot 为 3.2（SIBLING 同级）");
        assertTrue(containsTitleRec(n32, "运行环境"),
                "3.2 子树根标题应包含『运行环境』（3.10 运行环境设计）");

        // (3) 关键回归点：3.10 下的 开发/测试/运行环境 三个子章节必须全部保留
        //     （3.10.2 / 3.10.3 曾因子树塌缩而丢失）
        assertTrue(containsTitleRec(n32, "开发环境"),
                "合并后 3.2 子树应保留『开发环境』子章节（3.10.1）");
        assertTrue(containsTitleRec(n32, "测试环境"),
                "合并后 3.2 子树应保留『测试环境』子章节（3.10.2，曾被认为丢失）");
        assertTrue(containsTitleRec(n32, "运行环境"),
                "合并后 3.2 子树应保留『运行环境』子章节（3.10.3，曾被认为丢失）");

        // (3b) 原 3.10.* 编号应已 reroot，不再残留
        assertFalse(containsNumberPrefixRec(n32, "3.10"),
                "合并后不应再残留源编号 3.10.*，应已 reroot 为 3.2.*");

        // (4) 原兄弟顺次后移：原 3.2 场景 → 3.3，3.3 统一工作台 → 3.4，3.4 安全防护 → 3.5
        SectionNode n33 = rout.findByNumber("3.3");
        SectionNode n34 = rout.findByNumber("3.4");
        SectionNode n35 = rout.findByNumber("3.5");
        assertNotNull(n33, "原 3.2 应顺次后移为 3.3（重新编号）");
        assertNotNull(n34, "原 3.3 应顺次后移为 3.4（重新编号）");
        assertNotNull(n35, "原 3.4 应顺次后移为 3.5（重新编号）");
        assertTrue(containsTitleRec(n33, "场景"),
                "3.3 应为原 3.2『场景』章节（编号重排）");
        assertTrue(containsTitleRec(n34, "统一工作台"),
                "3.4 应为原 3.3『统一工作台』章节（编号重排）");
        assertTrue(containsTitleRec(n35, "安全防护"),
                "3.5 应为原 3.4『安全防护』章节（编号重排）");

        // (4b) 关键回归点：被位移的顶层章节 3.3 下面整棵子树必须同步后移为 3.3.x，
        //      不能残留 3.2.x（截图反馈的问题）。
        assertTrue(allNumbersStartWith(n33, "3.3"),
                "3.3 场景下的整棵子树应同步后移为 3.3.x");
        assertFalse(containsNumberPrefixRec(n33, "3.2"),
                "3.3 场景子树中不应再残留旧前缀 3.2.x");

        System.out.println("[校验✓] 3.10 SIBLING 合并：3.2 根='"
                + n32.getHeadingText() + "', 子树节点数=" + countRec(n32));
    }

    private static boolean containsTitle(SectionNode node, String kw) {
        String t = node.getHeadingText();
        return t != null && t.contains(kw);
    }

    private static boolean containsTitleRec(SectionNode node, String kw) {
        if (containsTitle(node, kw)) return true;
        for (SectionNode c : node.getChildren()) {
            if (containsTitleRec(c, kw)) return true;
        }
        return false;
    }

    private static boolean containsNumberPrefixRec(SectionNode node, String prefix) {
        String num = node.getSectionNumber();
        if (num != null && num.startsWith(prefix)) return true;
        for (SectionNode c : node.getChildren()) {
            if (containsNumberPrefixRec(c, prefix)) return true;
        }
        return false;
    }

    private static boolean allNumbersStartWith(SectionNode node, String prefix) {
        String num = node.getSectionNumber();
        if (num != null && !num.startsWith(prefix)) return false;
        for (SectionNode c : node.getChildren()) {
            if (!allNumbersStartWith(c, prefix)) return false;
        }
        return true;
    }

    private static int countRec(SectionNode node) {
        int n = 1;
        for (SectionNode c : node.getChildren()) n += countRec(c);
        return n;
    }
}
