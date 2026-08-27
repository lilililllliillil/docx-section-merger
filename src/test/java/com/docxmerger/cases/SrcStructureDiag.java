package com.docxmerger.cases;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;

/**
 * 诊断：打开真实 2.docx，构建章节树，定位 "海易办移动端升级" 标题，
 * 打印其被检测到的层级、样式 ID、outlineLvl，以及从根到该节点的路径，
 * 用于判断源文档深层标题的层级是否被正确识别（这是合并后样式/章节数错乱的根因）。
 */
public class SrcStructureDiag {

    private static final String DOC2 = TestFiles.DOC2;

    @Test
    void dumpHaiyibanLevel() throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(DOC2))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            // 递归查找含 "海易办" 的节点
            SectionNode hit = find(root, "海易办");
            if (hit == null) {
                System.out.println("[DIAG] 未在章节树中找到含 '海易办' 的标题节点");
            } else {
                System.out.println("[DIAG] 命中节点: number=" + hit.getSectionNumber()
                        + " level=" + hit.getHeadingLevel()
                        + " text=" + hit.getHeadingText());
                XWPFParagraph p = hit.getHeadingParagraph();
                if (p != null) {
                    System.out.println("[DIAG] getStyle()=" + p.getStyle());
                    var hl = HeadingDetector.detectHeadingLevel(p);
                    System.out.println("[DIAG] detectHeadingLevel=" + hl);
                    // 打印 pPr 原始 XML 关键部分
                    try {
                        String xml = p.getCTP().getPPr() == null ? "(no pPr)"
                                : p.getCTP().getPPr().xmlText();
                        System.out.println("[DIAG] pPr=" + xml);
                    } catch (Exception e) {
                        System.out.println("[DIAG] pPr read err=" + e.getMessage());
                    }
                }
                // 打印从根到命中节点的路径
                printPath(hit);
            }
            // 顺便打印顶层章节结构（前若干层）
            System.out.println("[DIAG] === 顶层结构 ===");
            printTree(root, 0, 40);
        }
    }

    private SectionNode find(SectionNode node, String key) {
        if (node.getHeadingText() != null && node.getHeadingText().contains(key)) return node;
        for (SectionNode c : node.getChildren()) {
            SectionNode r = find(c, key);
            if (r != null) return r;
        }
        return null;
    }

    private void printPath(SectionNode node) {
        StringBuilder sb = new StringBuilder();
        SectionNode cur = node;
        while (cur != null) {
            sb.insert(0, (cur.getSectionNumber().isEmpty() ? "(root)" : cur.getSectionNumber())
                    + "[" + cur.getHeadingLevel() + "] "
                    + (cur.getHeadingText() == null ? "" : cur.getHeadingText().substring(0, Math.min(20, cur.getHeadingText().length())))
                    + "  <-  ");
            cur = cur.getParent();
        }
        System.out.println("[DIAG] PATH: " + sb);
    }

    private void printTree(SectionNode node, int indent, int limit) {
        if (limit <= 0) return;
        if (node.getHeadingLevel() > 0) {
            System.out.println("  ".repeat(indent) + node.getSectionNumber() + " [L" + node.getHeadingLevel()
                    + "] " + (node.getHeadingText() == null ? "" : node.getHeadingText().substring(0, Math.min(30, node.getHeadingText().length()))));
        }
        for (SectionNode c : node.getChildren()) {
            printTree(c, indent + 1, limit - 1);
        }
    }
}
