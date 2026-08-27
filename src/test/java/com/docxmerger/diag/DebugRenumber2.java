package com.docxmerger.diag;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.renumberer.HeadingRenumberer;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class DebugRenumber2 {
    private static final Pattern HEADING_NUMBER_PATTERN = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\s*");

    public static void main(String[] args) throws Exception {
        String outputFile = "TC01_child_h2_to_h1.docx";
        
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== 重编号前 ===");
            SectionNode root = SectionTreeBuilder.build(doc);
            
            // 找到 3.11 的标题段落
            SectionNode node311 = root.findByNumber("3.11");
            if (node311 != null) {
                XWPFParagraph para = node311.getHeadingParagraph();
                System.out.println("3.11 标题: '" + para.getText() + "'");
                System.out.println("Runs 数量: " + para.getRuns().size());
                for (int i = 0; i < para.getRuns().size(); i++) {
                    XWPFRun run = para.getRuns().get(i);
                    System.out.println("  Run " + i + ": '" + run.getText(0) + "'");
                }
            }
            
            // 手动调用重编号
            System.out.println("\n=== 调用 HeadingRenumberer.renumber ===");
            HeadingRenumberer.renumber(doc);
            
            // 检查重编号后的结果
            System.out.println("\n=== 重编号后 ===");
            SectionNode root2 = SectionTreeBuilder.build(doc);
            SectionNode node311_2 = root2.findByNumber("3.11");
            if (node311_2 != null) {
                XWPFParagraph para = node311_2.getHeadingParagraph();
                System.out.println("3.11 标题: '" + para.getText() + "'");
            }
            
            // 手动测试 replaceHeadingNumber
            System.out.println("\n=== 手动测试 replaceHeadingNumber ===");
            XWPFParagraph para = node311.getHeadingParagraph();
            String oldNumber = "2.2";
            String newNumber = "3.11";
            
            List<XWPFRun> runs = para.getRuns();
            System.out.println("Runs:");
            for (int i = 0; i < runs.size(); i++) {
                XWPFRun run = runs.get(i);
                System.out.println("  Run " + i + ": '" + run.getText(0) + "'");
            }
            
            String fullText = para.getText();
            System.out.println("fullText: '" + fullText + "'");
            System.out.println("oldNumber: '" + oldNumber + "'");
            System.out.println("newNumber: '" + newNumber + "'");
            
            int numStartIdx = fullText.indexOf(oldNumber);
            System.out.println("numStartIdx: " + numStartIdx);
            
            if (numStartIdx >= 0) {
                int numEndIdx = numStartIdx + oldNumber.length();
                System.out.println("numEndIdx: " + numEndIdx);
                
                // 找到包含编号的 run
                int charOffset = 0;
                for (XWPFRun run : runs) {
                    String runText = run.getText(0);
                    if (runText == null || runText.isEmpty()) continue;
                    
                    int runStart = charOffset;
                    int runEnd = charOffset + runText.length();
                    System.out.println("runStart=" + runStart + ", runEnd=" + runEnd + ", runText='" + runText + "'");
                    
                    if (runStart <= numStartIdx && runEnd > numStartIdx) {
                        String beforeNum = runText.substring(0, numStartIdx - runStart);
                        System.out.println("beforeNum: '" + beforeNum + "'");
                        if (runEnd >= numEndIdx) {
                            String afterNum = runText.substring(numEndIdx - runStart);
                            System.out.println("afterNum: '" + afterNum + "'");
                            System.out.println("设置文本: '" + beforeNum + newNumber + afterNum + "'");
                            run.setText(beforeNum + newNumber + afterNum, 0);
                            System.out.println("设置后 runText: '" + run.getText(0) + "'");
                            break;
                        }
                    }
                    charOffset = runEnd;
                }
            }
            
            // 保存并重新读取
            String tempFile = "TC01_debug.docx";
            try (FileOutputStream fos = new FileOutputStream(tempFile)) {
                doc.write(fos);
            }
            
            try (FileInputStream fis2 = new FileInputStream(tempFile);
                 XWPFDocument doc2 = new XWPFDocument(fis2)) {
                System.out.println("\n=== 保存后重新读取 ===");
                SectionNode root3 = SectionTreeBuilder.build(doc2);
                SectionNode node311_3 = root3.findByNumber("3.11");
                if (node311_3 != null) {
                    System.out.println("3.11 标题: '" + node311_3.getHeadingParagraph().getText() + "'");
                }
            }
        }
    }
}
