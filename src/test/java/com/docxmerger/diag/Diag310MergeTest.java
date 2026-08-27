package com.docxmerger.diag;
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

@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class Diag310MergeTest {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC2 = "K:\\90_ws_a\\docx-section-merger\\work\\large\\2.docx";

    @BeforeAll
    static void setupPoi() {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    private static void dump(SectionNode root, int maxDepth) {
        System.out.println(root.toTreeString(maxDepth));
    }

    private static SectionNode tree(Path p) throws Exception {
        try (FileInputStream fis = new FileInputStream(p.toFile());
             XWPFDocument doc = new XWPFDocument(fis)) {
            return SectionTreeBuilder.build(doc);
        }
    }

    @Test
    void diag310Merge() throws Exception {
        System.out.println("\n========== 3.docx 章节树（深度3） ==========");
        SectionNode r3 = tree(Path.of(DOC3));
        dump(r3, 3);

        System.out.println("\n========== 2.docx 章节树（深度4） ==========");
        SectionNode r2 = tree(Path.of(DOC2));
        dump(r2, 4);

        System.out.println("\n========== 执行合并：3.10 -> 3.1.1.1 CHILD ==========");
        Path out = Files.createTempFile("diag-310-merge", ".docx");
        MergePlan plan = new MergePlan(Path.of(DOC2), out);
        plan.addRule(new MergeRule(Path.of(DOC3), "3.10", "3.1.1.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        System.out.println("\n========== 输出文档章节树（深度5） ==========");
        SectionNode rout = tree(out);
        dump(rout, 5);

        // 检查 3.10 是否还在
        SectionNode src310 = r3.findByNumber("3.10");
        System.out.println("\n源 3.docx 中 3.10 子章节数: " + (src310 != null ? src310.getChildren().size() : -1));
        if (src310 != null) {
            for (SectionNode c : src310.getChildren()) {
                System.out.println("  子: " + c.getSectionNumber() + " " + c.getHeadingText());
            }
        }

        // 检查输出中 3.10 是否出现（重编号后可能不同）
        SectionNode out310 = rout.findByNumber("3.10");
        System.out.println("输出中是否还有 3.10: " + (out310 != null));

        // 检查输出中 3.1.1.1 下新增子章节
        SectionNode t3111 = rout.findByNumber("3.1.1.1");
        System.out.println("输出中 3.1.1.1 子章节数: " + (t3111 != null ? t3111.getChildren().size() : -1));
        if (t3111 != null) {
            for (SectionNode c : t3111.getChildren()) {
                System.out.println("  子: " + c.getSectionNumber() + " " + c.getHeadingText());
            }
        }

        // 检查输出中是否有 运行环境设计
        SectionNode runtimeEnvNode = findNode(rout, "运行环境设计");
        boolean hasRuntimeEnv = runtimeEnvNode != null;
        System.out.println("输出中是否找到 运行环境设计: " + hasRuntimeEnv);
        if (hasRuntimeEnv) {
            System.out.println("找到运行环境设计节点: " + runtimeEnvNode.getSectionNumber() + " " + runtimeEnvNode.getHeadingText());
            System.out.println("  其子章节:");
            for (SectionNode c : runtimeEnvNode.getChildren()) {
                System.out.println("    " + c.getSectionNumber() + " " + c.getHeadingText() + " [children=" + c.getChildren().size() + "]");
                for (SectionNode gc : c.getChildren()) {
                    System.out.println("      " + gc.getSectionNumber() + " " + gc.getHeadingText());
                }
            }
        }

        for (String kw : new String[]{"开发环境", "测试环境", "运行环境"}) {
            SectionNode n = findNode(rout, kw);
            System.out.println("输出中 '" + kw + "' 节点: " + (n != null ? n.getSectionNumber() + " " + n.getHeadingText() : "未找到"));
        }
    }

    private static SectionNode findNode(SectionNode root, String keyword) {
        if (root.getHeadingText() != null && root.getHeadingText().contains(keyword)) return root;
        for (SectionNode c : root.getChildren()) {
            SectionNode f = findNode(c, keyword);
            if (f != null) return f;
        }
        return null;
    }
}
