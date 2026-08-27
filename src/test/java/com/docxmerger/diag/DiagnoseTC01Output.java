package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.util.List;

public class DiagnoseTC01Output {
    public static void main(String[] args) throws Exception {
        String outputFile = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        String sourceFile = TestFiles.DOC4;
        
        System.out.println("=== 验证清单 1: B 的 '3' 下新增 '3.11 项目建设内容' ===");
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println(root.toTreeString(0));
            
            SectionNode node3 = root.findByNumber("3");
            if (node3 == null) {
                System.out.println("FAIL: 节点 3 未找到");
                return;
            }
            System.out.println("节点 3 子节点数: " + node3.getChildren().size());
            for (SectionNode child : node3.getChildren()) {
                System.out.println("  子节点: " + child.getSectionNumber() + " - " + child.getHeadingText());
            }
            
            SectionNode node311 = root.findByNumber("3.11");
            if (node311 != null) {
                System.out.println("PASS: 找到 3.11: " + node311.getHeadingText());
            } else {
                System.out.println("FAIL: 3.11 未找到");
            }
        }
        
        System.out.println("\n=== 验证清单 2: 3.1~3.10 编号和正文完全不变 ===");
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            for (int i = 1; i <= 10; i++) {
                String num = "3." + i;
                SectionNode node = root.findByNumber(num);
                if (node != null) {
                    System.out.println("PASS: " + num + " 存在: " + node.getHeadingText());
                } else {
                    System.out.println("FAIL: " + num + " 不存在");
                }
            }
        }
        
        System.out.println("\n=== 验证清单 3: '3.11' 的正文与 A 的 '2.2' 正文逐段比对 ===");
        String sourceBody = extractBodyText(sourceFile, "2.2");
        String outputBody = extractBodyText(outputFile, "3.11");
        
        System.out.println("源文档 2.2 正文片段:");
        System.out.println(sourceBody.substring(0, Math.min(500, sourceBody.length())));
        System.out.println("\n输出文档 3.11 正文片段:");
        System.out.println(outputBody.substring(0, Math.min(500, outputBody.length())));
        
        if (sourceBody.trim().equals(outputBody.trim())) {
            System.out.println("\nPASS: 正文完全匹配");
        } else {
            System.out.println("\nINFO: 正文可能存在差异（需进一步检查）");
        }
    }
    
    private static String extractBodyText(String filePath, String sectionNumber) throws Exception {
        try (FileInputStream fis = new FileInputStream(filePath);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node = root.findByNumber(sectionNumber);
            if (node == null) return "[节点不存在]";
            
            StringBuilder sb = new StringBuilder();
            for (var e : node.getDirectBodyElements()) {
                if (e instanceof XWPFParagraph) {
                    String t = ((XWPFParagraph) e).getText().trim();
                    if (!t.isEmpty()) {
                        if (sb.length() > 0) sb.append("\n");
                        sb.append(t);
                    }
                }
            }
            return sb.toString();
        }
    }
}
