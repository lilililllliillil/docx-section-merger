package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;

public class DiagnoseSource {
    public static void main(String[] args) throws Exception {
        System.out.println("Starting diagnosis...");
        String sourceFile = TestFiles.DOC4;
        
        try (FileInputStream fis = new FileInputStream(sourceFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== Source File: 4.docx ===");
            System.out.println("Total paragraphs: " + doc.getParagraphs().size());
            System.out.println("Total body elements: " + doc.getBodyElements().size());
            
            // Print all paragraphs with their styles and heading detection
            for (int i = 0; i < doc.getParagraphs().size() && i < 200; i++) {
                XWPFParagraph para = doc.getParagraphs().get(i);
                String text = para.getText().trim();
                if (text.isEmpty()) continue;
                
                String style = para.getStyle();
                
                // Check if this is a heading
                boolean isHeading = false;
                int level = -1;
                if (style != null) {
                    String lower = style.toLowerCase();
                    if (lower.startsWith("heading")) {
                        isHeading = true;
                        try {
                            level = Integer.parseInt(lower.replaceAll("(?i)heading", ""));
                        } catch (NumberFormatException e) {}
                    }
                }
                
                // Check outlineLvl
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = para.getCTP();
                if (ctp.isSetPPr()) {
                    org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
                    if (pPr.isSetOutlineLvl()) {
                        level = pPr.getOutlineLvl().getVal().intValue() + 1;
                        isHeading = true;
                    }
                }
                
                if (isHeading) {
                    System.out.println("[" + i + "] Heading " + level + " [style=" + style + "]: " + text.substring(0, Math.min(text.length(), 80)));
                }
            }
            
            System.out.println("\n=== Body Elements (first 100) ===");
            for (int i = 0; i < doc.getBodyElements().size() && i < 100; i++) {
                IBodyElement element = doc.getBodyElements().get(i);
                if (element instanceof XWPFParagraph) {
                    String text = ((XWPFParagraph) element).getText().trim();
                    if (!text.isEmpty()) {
                        System.out.println("[" + i + "] P: " + text.substring(0, Math.min(text.length(), 80)));
                    }
                }
            }
        }
        System.out.println("Diagnosis complete.");
    }
}
