package com.docxmerger.cases;
import com.docxmerger.TestFiles;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/**
 * 合并并直接检查落盘文件里 功能列表 / 海易办移动端 的：原始文本、outlineLvl、章节号、祖先链。
 * 用于验证“落盘后插入子树层级未正确序列化 → 重嵌套翻转”的假设。
 */
public class DiagMergeAndInspect {

    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC2 = "K:\\90_ws_a\\docx-section-merger\\work\\large\\2.docx";

    @BeforeAll
    static void setupPoi() {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    private static String outlineLvl(XWPFParagraph p) {
        try {
            var ctp = p.getCTP();
            if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
                return ctp.getPPr().getOutlineLvl().getVal().toString();
            }
        } catch (Exception e) { return "ERR:" + e.getMessage(); }
        return "none";
    }

    @Test
    void mergeAndInspect() throws Exception {
        Path out = Files.createTempFile("diag-merge-inspect", ".docx");
        MergePlan plan = new MergePlan(Path.of(DOC2), out);
        plan.addRule(new MergeRule(Path.of(DOC3), "3.10", "3.1.1.1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);
        System.out.println("[INSPECT] 输出文件: " + out);

        try (FileInputStream fis = new FileInputStream(out.toFile());
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            for (String kw : new String[]{"功能列表", "海易办移动端"}) {
                java.util.List<SectionNode> hits = new java.util.ArrayList<>();
                find(root, kw, hits);
                for (SectionNode h : hits) {
                    XWPFParagraph p = h.getHeadingParagraph();
                    StringBuilder anc = new StringBuilder();
                    SectionNode cur = h.getParent();
                    java.util.List<String> a = new java.util.ArrayList<>();
                    while (cur != null) { a.add(0, cur.getSectionNumber() + "(lvl" + cur.getHeadingLevel() + ")"); cur = cur.getParent(); }
                    anc.append(String.join(" / ", a));
                    System.out.println("[INSPECT] '" + kw + "' num=" + h.getSectionNumber()
                            + " lvl=" + h.getHeadingLevel()
                            + " outlineLvl=" + (p != null ? outlineLvl(p) : "n/a")
                            + " rawText='" + (p != null ? p.getText() : "") + "'"
                            + " 祖先=" + anc);
                }
                if (hits.isEmpty()) System.out.println("[INSPECT] !! 落盘文件未找到 '" + kw + "'");
            }
        }
        System.out.println("INSPECT_DONE");
    }

    private static void find(SectionNode n, String kw, java.util.List<SectionNode> acc) {
        String t = n.getHeadingText();
        if (t != null && t.contains(kw)) acc.add(n);
        for (SectionNode c : n.getChildren()) find(c, kw, acc);
    }
}
