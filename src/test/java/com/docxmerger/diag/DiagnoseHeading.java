package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.Optional;

public class DiagnoseHeading {
    public static void main(String[] args) throws Exception {
        String sourceFile = TestFiles.DOC4;
        
        try (FileInputStream fis = new FileInputStream(sourceFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== 段落样式分析 (前150个段落) ===");
            int paraCount = 0;
            for (XWPFParagraph para : doc.getParagraphs()) {
                String text = para.getText().trim();
                if (text.isEmpty()) continue;
                
                String style = para.getStyle();
                Optional<Integer> levelOpt = HeadingDetector.detectHeadingLevel(para);
                
                String marker = levelOpt.isPresent() ? "[H" + levelOpt.get() + "]" : "[--]";
                System.out.printf("%s style=%-10s text=%s%n", marker, style, text.substring(0, Math.min(text.length(), 100)));
                
                paraCount++;
                if (paraCount > 150) break;
            }
            
            System.out.println("\n=== 章节树结构 ===");
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println(root.toTreeString(0));
            
            System.out.println("\n=== 详细body元素分析 (前80个) ===");
            for (int i = 0; i < doc.getBodyElements().size() && i < 80; i++) {
                IBodyElement element = doc.getBodyElements().get(i);
                if (element instanceof XWPFParagraph) {
                    XWPFParagraph para = (XWPFParagraph) element;
                    String text = para.getText().trim();
                    if (text.isEmpty()) continue;
                    
                    String style = para.getStyle();
                    Optional<Integer> levelOpt = HeadingDetector.detectHeadingLevel(para);
                    
                    String marker = levelOpt.isPresent() ? "[H" + levelOpt.get() + "]" : "[--]";
                    System.out.printf("[%2d] %s style=%-10s | %s%n", i, marker, style, text.substring(0, Math.min(text.length(), 90)));
                }
            }
        }
    }
}
