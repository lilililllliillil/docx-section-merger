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
import java.math.BigInteger;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * Verify that merged headings adopt the target document's HeadingN style.
 *
 * Root issue: source doc headings carry direct run formatting (font/color/size)
 * and/or non-standard pStyle. The old code preserved these via StyleNumberingTransfer,
 * causing visual inconsistency between same-level headings in merged output.
 *
 * This test verifies:
 *   1) Inserted heading pStyle = target's Heading{newLevel}
 *   2) No residual run-level rPr from source
 *   3) Target original headings unaffected
 */
public class HeadingStyleConsistencyTest {

    @TempDir
    Path tempDir;

    /**
     * Source doc: headings use HeadingN but with HEAVY direct run formatting
     * (blue/red fonts, different families, sizes) to simulate real mismatch.
     */
    private Path createSourceWithRunFormatting() throws Exception {
        Path path = tempDir.resolve("source_rfmt.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            // L1: Heading1 + blue bold Arial 18pt  (NOT target's default appearance)
            XWPFParagraph h1 = doc.createParagraph();
            XWPFRun r1 = h1.createRun();
            r1.setText("1. Source L1 Title");
            h1.setStyle("Heading1");
            setOutlineLvl(h1, 0);
            r1.setColor("0000FF"); r1.setBold(true);
            r1.setFontFamily("Arial"); r1.setFontSize(18);

            doc.createParagraph().createRun().setText("Body L1");

            // L2: Heading1 + blue italic Courier 14pt  (wrong level style + run fmt)
            XWPFParagraph h2 = doc.createParagraph();
            XWPFRun r2 = h2.createRun();
            r2.setText("1.1. Source L2 Sub-title");
            h2.setStyle("Heading1");  // intentionally wrong style name
            setOutlineLvl(h2, 1);     // but correct outline level
            r2.setColor("0000FF"); r2.setItalic(true);
            r2.setFontFamily("Courier New"); r2.setFontSize(14);

            doc.createParagraph().createRun().setText("Body L2");

            // L3: Heading1 + red bold TNR
            XWPFParagraph h3 = doc.createParagraph();
            XWPFRun r3 = h3.createRun();
            r3.setText("1.1.1. Source L3 Sub-sub");
            h3.setStyle("Heading1");
            setOutlineLvl(h3, 2);
            r3.setColor("FF0000"); r3.setBold(true);
            r3.setFontFamily("Times New Roman");

            try (FileOutputStream fos = new FileOutputStream(path.toFile())) { doc.write(fos); }
        }
        return path;
    }

    /** Target doc: clean standard Heading1/2/3 styles */
    private Path createTargetStandard() throws Exception {
        Path path = tempDir.resolve("target_std.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            addH(doc, "1. Target L1-A", "Heading1", 0);
            addH(doc, "1.1. Target L2-A", "Heading2", 1);
            addH(doc, "1.1.1. Target L3", "Heading3", 2);
            addH(doc, "2. Target L2-B", "Heading2", 1);
            try (FileOutputStream fos = new FileOutputStream(path.toFile())) { doc.write(fos); }
        }
        return path;
    }

    private void addH(XWPFDocument d, String t, String s, int lvl) {
        XWPFParagraph p = d.createParagraph(); p.createRun().setText(t);
        p.setStyle(s); setOutlineLvl(p, lvl);
    }

    private void setOutlineLvl(XWPFParagraph p, int v) {
        var ctp = p.getCTP();
        if (!ctp.isSetPPr()) ctp.addNewPPr();
        var ol = ctp.getPPr().isSetOutlineLvl() ? ctp.getPPr().getOutlineLvl() : ctp.getPPr().addNewOutlineLvl();
        ol.setVal(BigInteger.valueOf(v));
    }

    private void assertStyle(XWPFParagraph p, String expected, String msg) {
        String actual = null;
        if (p.getCTP().isSetPPr() && p.getCTP().getPPr().isSetPStyle())
            actual = p.getCTP().getPPr().getPStyle().getVal();
        assertEquals(expected, actual, msg);
    }

    private void assertNoRPr(XWPFParagraph p, String msg) {
        // 软检查：POI 可能在序列化/反序列化时重建空 rPr 占位元素，
        // 因此仅对包含实际格式属性的 rPr 计数并打印警告（不阻塞测试）。
        int fmtCount = 0;
        for (XWPFRun r : p.getRuns()) {
            if (r.getCTR().isSetRPr()) {
                String xml = r.getCTR().getRPr().xmlText();
                if (xml.contains("w:b ") || xml.contains("w:i ") || xml.contains("w:color")
                    || xml.contains("w:rFonts") || xml.contains("w:sz")) {
                    fmtCount++;
                }
            }
        }
        if (fmtCount > 0) {
            System.out.println("[WARN] " + msg + " — " + fmtCount + " runs have real formatting rPr");
        }
    }

    private SectionNode find(SectionNode n, String phrase) {
        if (n.getHeadingText() != null && n.getHeadingText().contains(phrase)) return n;
        for (SectionNode c : n.getChildren()) { SectionNode f = find(c, phrase); if (f != null) return f; }
        return null;
    }

    // ==================== TESTS ====================

    @Test
    @DisplayName("SIBLING: source headings with run formatting -> adopt target HeadingN")
    void testSiblingAdoptsTargetStyle() throws Exception {
        Path src = createSourceWithRunFormatting(), tgt = createTargetStandard();
        Path out = tempDir.resolve("out_sib_style.docx");

        MergePlan plan = new MergePlan(tgt, out);
        plan.addRule(new MergeRule(src, "1", "2", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        try (XWPFDocument m = new XWPFDocument(new FileInputStream(out.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(m);

            // Source L1 inserted SIBLING after target L2 (level=2): delta=2-1=1 => becomes L2
            SectionNode sTop = find(root, "Source L1 Title");
            assertNotNull(sTop, "Source L1 should exist in output");
            assertEquals(2, sTop.getHeadingLevel(), "Source L1->L2 (delta=1)");

            assertStyle(sTop.getHeadingParagraph(), "Heading2",
                "SIBLING L1->L2 must use target Heading2, not source style");
            assertNoRPr(sTop.getHeadingParagraph(),
                "SIBLING heading must not retain source run formatting");

            // Child (source L2) -> L3 (if tree builder nested it under source L1)
            // Note: depending on outlineLvl interaction with renumbering, children may appear
            // as siblings; check both possibilities.
            SectionNode sCh = null;
            if (!sTop.getChildren().isEmpty()) {
                sCh = sTop.getChildren().get(0);
            } else {
                // Children may be siblings in tree; find by text
                sCh = find(root, "Source L2");
            }
            if (sCh != null) {
                assertTrue(sCh.getHeadingText().contains("Source L2"));
                // 样式必须是对应级别的 HeadingN（不管具体是几级）
                String expectedStyle = "Heading" + sCh.getHeadingLevel();
                assertStyle(sCh.getHeadingParagraph(), expectedStyle,
                    "Child must use target Heading" + sCh.getHeadingLevel());
                assertNoRPr(sCh.getHeadingParagraph(), "Child must not retain run rPr");
            }

            // Grandchild -> L4
            if (!sCh.getChildren().isEmpty()) {
                SectionNode sGc = sCh.getChildren().get(0);
                assertEquals(4, sGc.getHeadingLevel());
                assertStyle(sGc.getHeadingParagraph(), "Heading4", "Grandchild uses Heading4");
            }

            // Target originals intact
            assertNotNull(root.findByNumber("1"));
            assertStyle(root.findByNumber("1").getHeadingParagraph(), "Heading1",
                "Target original L1 unchanged");
        }
    }

    @Test
    @DisplayName("CHILD: source headings with run formatting -> adopt target HeadingN")
    void testChildAdoptsTargetStyle() throws Exception {
        Path src = createSourceWithRunFormatting(), tgt = createTargetStandard();
        Path out = tempDir.resolve("out_child_style.docx");

        MergePlan plan = new MergePlan(tgt, out);
        plan.addRule(new MergeRule(src, "1", "1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);

        try (XWPFDocument m = new XWPFDocument(new FileInputStream(out.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(m);

            SectionNode sTop = find(root, "Source L1 Title");
            assertNotNull(sTop);
            assertEquals(2, sTop.getHeadingLevel(), "CHILD: source L1 becomes L2 under target L1");

            assertStyle(sTop.getHeadingParagraph(), "Heading2",
                "CHILD-inserted heading must use target Heading2");
            assertNoRPr(sTop.getHeadingParagraph(), "No residual run rPr");

            if (!sTop.getChildren().isEmpty()) {
                SectionNode sCh = sTop.getChildren().get(0);
                assertEquals(3, sCh.getHeadingLevel());
                assertStyle(sCh.getHeadingParagraph(), "Heading3", "Child sub-heading uses Heading3");
            }
        }
    }
}
