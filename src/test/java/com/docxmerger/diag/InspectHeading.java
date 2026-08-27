package com.docxmerger.diag;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;

import java.io.FileInputStream;
import java.util.List;

public class InspectHeading {
    public static void main(String[] args) throws Exception {
        String outputFile = "TC01_child_h2_to_h1_v3.docx";
        
        try (FileInputStream fis = new FileInputStream(outputFile);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node311 = root.findByNumber("3.11");
            
            if (node311 == null) {
                System.out.println("FAIL: 3.11 未找到");
                return;
            }
            
            System.out.println("3.11 节点信息:");
            System.out.println("  sectionNumber: " + node311.getSectionNumber());
            System.out.println("  headingText: " + node311.getHeadingText());
            System.out.println("  headingLevel: " + node311.getHeadingLevel());
            
            XWPFParagraph para = node311.getHeadingParagraph();
            System.out.println("\n段落信息:");
            System.out.println("  getText(): '" + para.getText() + "'");
            System.out.println("  getStyle(): " + para.getStyle());
            System.out.println("  getRuns().size(): " + para.getRuns().size());
            
            System.out.println("\nRuns 详情:");
            for (int i = 0; i < para.getRuns().size(); i++) {
                XWPFRun run = para.getRuns().get(i);
                String text = run.getText(0);
                System.out.println("  Run " + i + ": '" + text + "'");
            }
            
            // 检查 bodyElements 中是否包含这个段落
            System.out.println("\nBody elements 中查找该段落:");
            List<IBodyElement> bodyElements = doc.getBodyElements();
            boolean found = false;
            for (int i = 0; i < bodyElements.size(); i++) {
                IBodyElement elem = bodyElements.get(i);
                if (elem == para) {
                    System.out.println("  在 bodyElements 索引 " + i + " 处找到");
                    found = true;
                    break;
                }
            }
            if (!found) {
                System.out.println("  在 bodyElements 中未找到！");
            }
            
            // 检查 CTBody 中的 XML
            System.out.println("\nCTBody XML 子元素:");
            CTBody body = doc.getDocument().getBody();
            org.apache.xmlbeans.XmlCursor cursor = body.newCursor();
            int idx = 0;
            if (cursor.toFirstChild()) {
                do {
                    javax.xml.namespace.QName name = cursor.getName();
                    if (name != null && "p".equals(name.getLocalPart())) {
                        org.apache.xmlbeans.XmlObject p = cursor.getObject();
                        String xml = p.xmlText();
                        if (xml.contains("项目建设内容")) {
                            System.out.println("  索引 " + idx + ": <w:p>...项目建设内容...</w:p>");
                        }
                    }
                    idx++;
                } while (cursor.toNextSibling());
            }
            cursor.dispose();
        }
    }
}
