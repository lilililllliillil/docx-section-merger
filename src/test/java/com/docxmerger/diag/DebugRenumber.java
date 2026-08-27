package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class DebugRenumber {
    private static final Pattern HEADING_NUMBER_PATTERN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\s*");
    
    public static void main(String[] args) throws Exception {
        String output = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        
        try (FileInputStream fis = new FileInputStream(output);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode n311 = root.findByNumber("3.11");
            if (n311 == null) {
                System.out.println("3.11 未找到");
                return;
            }
            
            XWPFParagraph para = n311.getHeadingParagraph();
            String text = para.getText();
            System.out.println("3.11 headingText: '" + text + "'");
            
            // 模拟 extractNumberFromHeading
            Matcher matcher = HEADING_NUMBER_PATTERN.matcher(text.trim());
            if (matcher.find()) {
                String number = matcher.group(1);
                System.out.println("extractNumberFromHeading: '" + number + "'");
                System.out.println("isValid: " + isValidSectionNumber(number));
            } else {
                System.out.println("extractNumberFromHeading: no match");
            }
            
            // 手动调用 renumberHeading
            System.out.println("\n手动重编号...");
            com.docxmerger.renumberer.HeadingRenumberer.renumber(doc);
            
            // 重新加载文档检查效果
            try (FileInputStream fis2 = new FileInputStream(output);
                 XWPFDocument doc2 = new XWPFDocument(fis2)) {
                SectionNode root2 = SectionTreeBuilder.build(doc2);
                SectionNode n311_2 = root2.findByNumber("3.11");
                if (n311_2 != null) {
                    System.out.println("重编号后 3.11 headingText: '" + n311_2.getHeadingParagraph().getText() + "'");
                }
            }
        }
    }
    
    private static boolean isValidSectionNumber(String number) {
        if (number == null || number.isEmpty()) return false;
        return number.matches("\\d+(?:\\.\\d+)*");
    }
}
