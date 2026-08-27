package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;

public class CheckStyle {
    public static void main(String[] args) throws Exception {
        String output = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        
        try (FileInputStream fis = new FileInputStream(output);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            
            // 检查 3.11
            SectionNode n311 = root.findByNumber("3.11");
            if (n311 != null) {
                XWPFParagraph p = n311.getHeadingParagraph();
                System.out.println("3.11 headingText: '" + p.getText() + "'");
                System.out.println("3.11 style: '" + p.getStyle() + "'");
                if (p.getCTP().getPPr() != null && p.getCTP().getPPr().getOutlineLvl() != null) {
                    System.out.println("3.11 outlineLvl: " + p.getCTP().getPPr().getOutlineLvl().getVal());
                } else {
                    System.out.println("3.11 outlineLvl: null");
                }
            }
            
            // 检查 3.1（对比）
            SectionNode n31 = root.findByNumber("3.1");
            if (n31 != null) {
                XWPFParagraph p = n31.getHeadingParagraph();
                System.out.println("3.1 headingText: '" + p.getText() + "'");
                System.out.println("3.1 style: '" + p.getStyle() + "'");
                if (p.getCTP().getPPr() != null && p.getCTP().getPPr().getOutlineLvl() != null) {
                    System.out.println("3.1 outlineLvl: " + p.getCTP().getPPr().getOutlineLvl().getVal());
                } else {
                    System.out.println("3.1 outlineLvl: null");
                }
            }
            
            // 检查 2.2（原始）
            SectionNode n22 = root.findByNumber("2.2");
            if (n22 != null) {
                XWPFParagraph p = n22.getHeadingParagraph();
                System.out.println("2.2 headingText: '" + p.getText() + "'");
                System.out.println("2.2 style: '" + p.getStyle() + "'");
            }
        }
    }
}
