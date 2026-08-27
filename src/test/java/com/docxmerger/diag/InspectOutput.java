package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.util.List;

public class InspectOutput {
    public static void main(String[] args) throws Exception {
        String outputFile = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== 输出文档段落详情（第61-80行）===");
            List<XWPFParagraph> paras = doc.getParagraphs();
            for (int i = 60; i < Math.min(80, paras.size()); i++) {
                XWPFParagraph p = paras.get(i);
                String style = p.getStyle();
                String text = p.getText();
                System.out.printf("[%d] style='%s' text='%s'%n", i, style, text.substring(0, Math.min(60, text.length())));
            }
            
            System.out.println("\n=== 搜索包含 '项目' 的段落 ===");
            for (int i = 0; i < paras.size(); i++) {
                XWPFParagraph p = paras.get(i);
                String text = p.getText();
                if (text.contains("项目") || text.contains("建设") || text.contains("3.11")) {
                    System.out.printf("[%d] style='%s' text='%s'%n", i, p.getStyle(), text.substring(0, Math.min(80, text.length())));
                }
            }
            
            System.out.println("\n=== 章节树（验证节点是否存在） ===");
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println(root.toTreeString(0));
            
            System.out.println("\n=== 3.11 节点的 body elements 详情 ===");
            SectionNode n311 = root.findByNumber("3.11");
            if (n311 != null) {
                System.out.println("headingText: " + n311.getHeadingText());
                System.out.println("headingParagraph text: '" + n311.getHeadingParagraph().getText() + "'");
                System.out.println("headingParagraph style: '" + n311.getHeadingParagraph().getStyle() + "'");
                System.out.println("directBodyElements: " + n311.getDirectBodyElements().size());
            }
        }
    }
}
