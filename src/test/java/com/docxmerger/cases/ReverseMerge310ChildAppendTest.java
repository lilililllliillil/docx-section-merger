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
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 反向合并回归：3.docx 的 3.10 章节以 CHILD 模式合并到 2.docx 的 3.1.1.1（功能列表）下。
 *
 * <p>用户诉求（"保原号 + 末位追加"）：
 *  1. 2.docx 原有章节编号必须<b>完全保留</b>——尤其顶层 3.x 不能因全局重编号被从根覆盖成 1.x；
 *  2. 合并进来的 3.10 子树应作为 3.1.1.1 的<b>最后一个子章节</b>追加（reroot 为 3.1.1.1.&lt;N+1&gt;），
 *     其子孙按相对编号一并 reroot（3.10.1 -> 3.1.1.1.&lt;N+1&gt;.1 …）；
 *  3. 3.10 子树下的 运行环境/测试环境/开发环境 等子章节必须完整保留，不得丢失。</p>
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class ReverseMerge310ChildAppendTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC2 = "K:\\90_ws_a\\docx-section-merger\\work\\large\\2.docx";

    @BeforeAll
    static void setupPoi() {
        // 2.docx 较大，放宽 Zip bomb 守卫以免解析被拒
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
    void merge310ChildAppendPreservesOriginalNumbers() throws Exception {
        // 合并前：记录 2.docx 中 3.1.1.1 原有的子章节数 N
        SectionNode r2 = tree(Path.of(DOC2));
        SectionNode t3111Before = r2.findByNumber("3.1.1.1");
        assertNotNull(t3111Before, "2.docx 应存在章节 3.1.1.1（功能列表）作为合并目标");
        int originalChildCount = t3111Before.getChildren().size();
        System.out.println("[前置] 2.docx 中 3.1.1.1 原有子章节数 N = " + originalChildCount);

        // 顶层 3.x 应存在（用于校验"保原号"：全局重编号会把它变成 1.x）
        assertNotNull(r2.findByNumber("3"), "2.docx 应存在顶层章节 3");

        // 执行合并：3.10 -> 3.1.1.1 CHILD
        Path out = Files.createTempFile("rev-310-merge", ".docx");
        MergePlan plan = new MergePlan(Path.of(DOC2), out);
        plan.addRule(new MergeRule(Path.of(DOC3), "3.10", "3.1.1.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        // 合并后校验
        SectionNode rout = tree(out);

        // (1) 保原号：3.1.1.1 编号不变
        SectionNode t3111After = rout.findByNumber("3.1.1.1");
        assertNotNull(t3111After, "合并后 3.1.1.1 必须仍存在且编号不变（保原号）");
        assertEquals("3.1.1.1", t3111After.getSectionNumber(),
                "3.1.1.1 编号应原样保留，不应被全局重编号覆盖");

        // (1b) 保原号：顶层 3 仍存在（未被从根重编号为 1）
        assertNotNull(rout.findByNumber("3"),
                "顶层章节 3 应保留（保原号）：全局重编号会错误地把它变成 1");

        // (2) 末位追加：3.1.1.1 子章节数 = N + 1，且新增的是最后一个子章节
        assertEquals(originalChildCount + 1, t3111After.getChildren().size(),
                "3.1.1.1 应正好新增 1 个子章节（末位追加）");
        SectionNode lastChild = t3111After.getChildren().get(t3111After.getChildren().size() - 1);
        String expectedLastNumber = "3.1.1.1." + (originalChildCount + 1);
        assertEquals(expectedLastNumber, lastChild.getSectionNumber(),
                "合并进来的 3.10 子树应 reroot 为 3.1.1.1 的末位子章节 " + expectedLastNumber);

        // (3) 3.10 子树下的 运行环境/测试环境/开发环境 子章节必须完整保留
        assertTrue(containsTitleRec(lastChild, "运行环境"),
                "合并后 3.10 子树应保留『运行环境/运行环境设计』相关章节");
        assertTrue(containsTitleRec(lastChild, "测试环境"),
                "合并后 3.10 子树应保留『测试环境』子章节（曾被认为丢失）");
        assertTrue(containsTitleRec(lastChild, "开发环境"),
                "合并后 3.10 子树应保留『开发环境』子章节（曾被认为丢失）");

        // (3b) 末位子章节的子孙编号应相对 reroot（形如 3.1.1.1.<N+1>.*），不再是源的 3.10.*
        assertFalse(containsNumberPrefixRec(lastChild, "3.10"),
                "合并后不应再残留源编号 3.10.*，应已全部 reroot 为 3.1.1.1.<N+1>.*");

        System.out.println("[校验✓] 3.1.1.1 保号=" + t3111After.getSectionNumber()
                + ", 末位子章节=" + lastChild.getSectionNumber()
                + " ('" + lastChild.getHeadingText() + "')");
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
}
