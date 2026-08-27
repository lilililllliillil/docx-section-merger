package com.docxmerger.diag;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;

public class VerifyTC01 {
    public static void main(String[] args) throws Exception {
        String outputFile = "TC01_child_h2_to_h1.docx";
        
        System.out.println("=== 验证 TC01 输出文件 ===");
        System.out.println("文件: " + outputFile);
        
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("\n文档章节结构:");
            System.out.println(root.toTreeString(0));
            
            // 验证 3.11 是否存在
            SectionNode node311 = root.findByNumber("3.11");
            if (node311 != null) {
                System.out.println("\n✓ PASS: 找到 3.11: " + node311.getHeadingText());
            } else {
                System.out.println("\n✗ FAIL: 3.11 未找到");
            }
            
            // 验证 3 的子节点数
            SectionNode node3 = root.findByNumber("3");
            if (node3 != null) {
                System.out.println("\n节点 3 的子节点数: " + node3.getChildren().size());
                for (SectionNode child : node3.getChildren()) {
                    System.out.println("  - " + child.getSectionNumber() + ": " + child.getHeadingText());
                }
            }
            
            // 检查所有段落文本，查找包含 "项目建设内容" 的段落
            System.out.println("\n=== 包含 '项目建设内容' 的段落 ===");
            for (XWPFParagraph para : doc.getParagraphs()) {
                String text = para.getText().trim();
                if (text.contains("项目建设内容")) {
                    String style = para.getStyle();
                    System.out.println("段落: '" + text + "' 样式: " + style);
                }
            }
        }
    }
}
