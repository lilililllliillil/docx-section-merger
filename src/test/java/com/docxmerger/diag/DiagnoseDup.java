package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.nio.file.Path;

public class DiagnoseDup {
    private static final String DOC4 = TestFiles.DOC4;
    private static final String TC03 = TestFiles.output("TC03_child_h3_with_subtree.docx").toString();

    public static void main(String[] args) throws Exception {
        System.out.println("=== 检查4.docx的3.10.1节点元素数量 ===");
        try (FileInputStream fis = new FileInputStream(DOC4);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node = root.findByNumber("3.10.1");
            if (node != null) {
                System.out.println("4.docx 3.10.1 headingText: " + node.getHeadingText());
                System.out.println("4.docx 3.10.1 allElements: " + node.getAllElements().size());
                System.out.println("4.docx 3.10.1 children: " + node.getChildren().size());
                for (int i = 0; i < node.getAllElements().size(); i++) {
                    IBodyElement e = node.getAllElements().get(i);
                    if (e instanceof XWPFParagraph) {
                        String text = ((XWPFParagraph) e).getText();
                        if (text.contains("3.10.1") || text.contains("硬件") || text.contains("软件") || text.contains("网络")) {
                            System.out.println("  [" + i + "] " + text.substring(0, Math.min(50, text.length())));
                        }
                    }
                }
            }
        }
        
        System.out.println("\n=== 检查TC03输出文档中的3.10.1相关段落 ===");
        try (FileInputStream fis = new FileInputStream(TC03);
             XWPFDocument doc = new XWPFDocument(fis)) {
            int count = 0;
            for (XWPFParagraph p : doc.getParagraphs()) {
                String text = p.getText();
                if (text.contains("3.10.1") || text.contains("硬件环境") || text.contains("软件环境") || text.contains("网络环境")) {
                    System.out.println("[" + count + "] style=" + p.getStyle() + ", text=" + text.substring(0, Math.min(60, text.length())));
                }
                count++;
            }
            System.out.println("总计段落数: " + doc.getParagraphs().size());
        }
    }
}
