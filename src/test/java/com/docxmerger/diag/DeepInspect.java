package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;
import org.apache.xmlbeans.XmlCursor;

import javax.xml.namespace.QName;
import java.io.FileInputStream;
import java.util.List;

public class DeepInspect {
    public static void main(String[] args) throws Exception {
        String doc3 = TestFiles.DOC3;
        String doc4 = TestFiles.DOC4;
        String output = TestFiles.output("TC01_child_h2_to_h1.docx").toString();

        System.out.println("=== 4.docx 的 2.2 节详细内容 ===");
        inspectSection(doc4, "2.2");

        System.out.println("\n=== 3.docx 的 3 节（目标位置）详细内容 ===");
        inspectSection(doc3, "3");

        System.out.println("\n=== 输出文档 3.11 节详细内容 ===");
        inspectSection(output, "3.11");

        System.out.println("\n=== 输出文档 3.10.3.3 之后的前20个段落 ===");
        inspectAfter31033(output);
    }

    private static void inspectSection(String filePath, String sectionNumber) throws Exception {
        try (FileInputStream fis = new FileInputStream(filePath);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node = root.findByNumber(sectionNumber);
            if (node == null) {
                System.out.println("节点 " + sectionNumber + " 未找到");
                return;
            }
            System.out.println("节点: " + node.getSectionNumber() + " - headingLevel=" + node.getHeadingLevel());
            System.out.println("标题文本: '" + node.getHeadingText() + "'");
            System.out.println("直接正文元素数: " + node.getDirectBodyElements().size());
            System.out.println("子节点数: " + node.getChildren().size());
            System.out.println("所有元素数: " + node.getAllElements().size());
            
            for (int i = 0; i < node.getDirectBodyElements().size(); i++) {
                var e = node.getDirectBodyElements().get(i);
                if (e instanceof XWPFParagraph) {
                    XWPFParagraph p = (XWPFParagraph) e;
                    System.out.println("  正文[" + i + "]: style='" + p.getStyle() + "' text='" + p.getText().substring(0, Math.min(50, p.getText().length())) + "...'");
                } else {
                    System.out.println("  正文[" + i + "]: " + e.getClass().getSimpleName());
                }
            }
        }
    }

    private static void inspectAfter31033(String filePath) throws Exception {
        try (FileInputStream fis = new FileInputStream(filePath);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node31033 = root.findByNumber("3.10.3.3");
            if (node31033 == null) {
                System.out.println("3.10.3.3 未找到");
                return;
            }
            
            List<IBodyElement> bodyElements = doc.getBodyElements();
            int startIdx = -1;
            for (int i = 0; i < bodyElements.size(); i++) {
                if (bodyElements.get(i) == node31033.getAllElements().get(node31033.getAllElements().size() - 1)) {
                    startIdx = i + 1;
                    break;
                }
            }
            
            if (startIdx < 0) {
                System.out.println("找不到 3.10.3.3 的最后一个元素");
                return;
            }
            
            System.out.println("从索引 " + startIdx + " 开始的前20个元素:");
            for (int i = startIdx; i < Math.min(startIdx + 20, bodyElements.size()); i++) {
                IBodyElement e = bodyElements.get(i);
                if (e instanceof XWPFParagraph) {
                    XWPFParagraph p = (XWPFParagraph) e;
                    String text = p.getText();
                    System.out.printf("  [%d] style='%s' text='%s'%n", i, p.getStyle(), 
                        text.substring(0, Math.min(60, text.length())));
                } else {
                    System.out.printf("  [%d] %s%n", i, e.getClass().getSimpleName());
                }
            }
            
            // 同时检查 CTBody 子元素
            System.out.println("\nCTBody 子元素类型分布:");
            CTBody body = doc.getDocument().getBody();
            XmlCursor cursor = body.newCursor();
            try {
                if (cursor.toFirstChild()) {
                    int pCount = 0, tblCount = 0, otherCount = 0;
                    do {
                        QName qName = cursor.getName();
                        if (qName != null) {
                            String name = qName.getLocalPart();
                            if ("p".equals(name)) pCount++;
                            else if ("tbl".equals(name)) tblCount++;
                            else otherCount++;
                        }
                    } while (cursor.toNextSibling());
                    System.out.println("  <w:p>: " + pCount + ", <w:tbl>: " + tblCount + ", 其他: " + otherCount);
                    System.out.println("  bodyElements.size(): " + bodyElements.size());
                }
            } finally {
                cursor.dispose();
            }
        }
    }
}
