package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.util.Optional;

public class DiagnoseTC03 {
    private static final String OUTPUT = TestFiles.output("TC03_child_h3_with_subtree.docx").toString();

    public static void main(String[] args) throws Exception {
        try (FileInputStream fis = new FileInputStream(OUTPUT);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== TC03 输出文档诊断 ===");
            System.out.println("文档总段落数: " + doc.getParagraphs().size());
            System.out.println("文档总body元素数: " + doc.getBodyElements().size());
            System.out.println();
            
            SectionNode root = SectionTreeBuilder.build(doc);
            
            // 检查 3.4 节点
            System.out.println("=== 3.4 节点详情 ===");
            SectionNode node34 = root.findByNumber("3.4");
            if (node34 != null) {
                System.out.println("sectionNumber: " + node34.getSectionNumber());
                System.out.println("headingText: " + node34.getHeadingText());
                System.out.println("headingLevel: " + node34.getHeadingLevel());
                System.out.println("children count: " + node34.getChildren().size());
                for (SectionNode child : node34.getChildren()) {
                    System.out.println("  child: " + child.getSectionNumber() + " -> " + child.getHeadingText() + " [level=" + child.getHeadingLevel() + "]");
                }
            }
            
            // 检查 3.4.4 节点
            System.out.println("\n=== 3.4.4 节点详情 ===");
            SectionNode node344 = root.findByNumber("3.4.4");
            if (node344 != null) {
                System.out.println("sectionNumber: " + node344.getSectionNumber());
                System.out.println("headingText: " + node344.getHeadingText());
                System.out.println("headingLevel: " + node344.getHeadingLevel());
                System.out.println("startIndex: " + node344.getStartIndex());
                System.out.println("endIndex: " + node344.getEndIndex());
                System.out.println("children count: " + node344.getChildren().size());
                for (SectionNode child : node344.getChildren()) {
                    System.out.println("  child: " + child.getSectionNumber() + " -> " + child.getHeadingText() + " [level=" + child.getHeadingLevel() + "]");
                }
            }
            
            // 检查 3.4.4.1 节点
            System.out.println("\n=== 3.4.4.1 节点详情 ===");
            SectionNode node3441 = root.findByNumber("3.4.4.1");
            if (node3441 != null) {
                System.out.println("sectionNumber: " + node3441.getSectionNumber());
                System.out.println("headingText: " + node3441.getHeadingText());
                System.out.println("headingLevel: " + node3441.getHeadingLevel());
                System.out.println("parent: " + (node3441.getParent() != null ? node3441.getParent().getSectionNumber() : "null"));
            }
            
            // 查找所有 3.4.4.x 节点的父节点
            System.out.println("\n=== 所有 H4 节点（3.4.x.x）的父节点 ===");
            findAllH4Parents(root, "3.4");
            
            // 检查所有段落的样式
            System.out.println("\n=== 文档中所有段落的样式检查（查找 H4 级别段落）===");
            for (int i = 0; i < doc.getParagraphs().size(); i++) {
                XWPFParagraph para = doc.getParagraphs().get(i);
                String text = para.getText().trim();
                if (text.isEmpty()) continue;
                
                Optional<Integer> level = HeadingDetector.detectHeadingLevel(para);
                String style = para.getStyle();
                if (level.isPresent() && level.get() >= 3) {
                    System.out.println("[" + i + "] level=" + level.get() + ", style='" + style + "', text='" + text.substring(0, Math.min(50, text.length())) + "'");
                }
            }
            
            // 打印完整的章节树
            System.out.println("\n=== 完整章节树 ===");
            System.out.println(root.toTreeString(0));
        }
    }
    
    private static void findAllH4Parents(SectionNode node, String prefix) {
        if (node.getHeadingLevel() > 0 && node.getSectionNumber().startsWith(prefix)) {
            System.out.println("  " + node.getSectionNumber() + " [level=" + node.getHeadingLevel() + "] -> parent=" + 
                (node.getParent() != null ? node.getParent().getSectionNumber() : "null") +
                ", text=" + node.getHeadingText());
        }
        for (SectionNode child : node.getChildren()) {
            findAllH4Parents(child, prefix);
        }
    }
}
