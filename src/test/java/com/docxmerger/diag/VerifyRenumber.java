package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.renumberer.HeadingRenumberer;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.util.List;

public class VerifyRenumber {
    public static void main(String[] args) throws Exception {
        String output = TestFiles.output("TC01_child_h2_to_h1.docx").toString();
        
        try (FileInputStream fis = new FileInputStream(output);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            System.out.println("=== 重编号前 ===");
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode n311 = root.findByNumber("3.11");
            if (n311 != null) {
                System.out.println("3.11 headingText before: '" + n311.getHeadingText() + "'");
            }
            
            // 执行重编号
            System.out.println("\n=== 执行 HeadingRenumberer.renumber ===");
            HeadingRenumberer.renumber(doc);
            
            System.out.println("\n=== 重编号后 ===");
            SectionNode root2 = SectionTreeBuilder.build(doc);
            SectionNode n311_2 = root2.findByNumber("3.11");
            if (n311_2 != null) {
                System.out.println("3.11 headingText after: '" + n311_2.getHeadingText() + "'");
            }
            
            // 检查 bodyElements 和 CTBody 的一致性
            System.out.println("\n=== bodyElements vs CTBody XML ===");
            List<IBodyElement> bodyElements = doc.getBodyElements();
            org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody ctBody = doc.getDocument().getBody();
            
            System.out.println("bodyElements.size(): " + bodyElements.size());
            System.out.println("CTBody children count: " + ctBody.getDomNode().getChildNodes().getLength());
            
            // 检查 bodyElements 列表末尾的元素
            if (!bodyElements.isEmpty()) {
                IBodyElement last = bodyElements.get(bodyElements.size() - 1);
                System.out.println("bodyElements last element class: " + last.getClass().getSimpleName());
                if (last instanceof XWPFParagraph) {
                    System.out.println("bodyElements last element text: '" + ((XWPFParagraph)last).getText() + "'");
                }
            }
            
            // 检查 CTBody 末尾的段落
            System.out.println("\n=== 搜索 CTBody 中所有包含 '2.2' 的段落 ===");
            for (int i = 0; i < bodyElements.size(); i++) {
                IBodyElement e = bodyElements.get(i);
                if (e instanceof XWPFParagraph) {
                    String text = ((XWPFParagraph) e).getText();
                    if (text.contains("2.2")) {
                        System.out.println("  bodyElements[" + i + "]: '" + text + "'");
                    }
                }
            }
        }
    }
}
