package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;

public class FinalVerify {
    public static void main(String[] args) throws Exception {
        String outputFile = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            SectionNode root = SectionTreeBuilder.build(doc);
            
            // 检查 3.11
            SectionNode node311 = root.findByNumber("3.11");
            if (node311 != null) {
                System.out.println("PASS: 找到 3.11");
                System.out.println("标题文本: " + node311.getHeadingText());
                System.out.println("标题级别: " + node311.getHeadingLevel());
                
                XWPFParagraph para = node311.getHeadingParagraph();
                System.out.println("段落样式: " + para.getStyle());
                System.out.println("段落文本: " + para.getText());
            } else {
                System.out.println("FAIL: 3.11 未找到");
            }
            
            // 检查节点 3 的子节点
            SectionNode node3 = root.findByNumber("3");
            if (node3 != null) {
                System.out.println("\n节点 3 的子节点数: " + node3.getChildren().size());
                for (SectionNode child : node3.getChildren()) {
                    System.out.println("  " + child.getSectionNumber() + ": " + child.getHeadingText());
                }
            }
        }
    }
}
