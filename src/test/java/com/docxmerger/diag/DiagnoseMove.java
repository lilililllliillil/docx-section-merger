package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;

public class DiagnoseMove {
    private static final String DOC3 = TestFiles.DOC3;
    private static final String DOC4 = TestFiles.DOC4;

    public static void main(String[] args) throws Exception {
        // 模拟TC03的拷贝过程，查看元素移动情况
        try (FileInputStream fis3 = new FileInputStream(DOC3);
             FileInputStream fis4 = new FileInputStream(DOC4)) {
            
            XWPFDocument targetDoc = new XWPFDocument(fis3);
            XWPFDocument sourceDoc = new XWPFDocument(fis4);
            
            SectionNode targetRoot = SectionTreeBuilder.build(targetDoc);
            SectionNode sourceRoot = SectionTreeBuilder.build(sourceDoc);
            
            // 找到源节点和目标节点
            SectionNode sourceSection = sourceRoot.findByNumber("3.10.1");
            SectionNode targetSection = targetRoot.findByNumber("3.4");
            
            if (sourceSection == null || targetSection == null) {
                System.out.println("找不到节点");
                return;
            }
            
            System.out.println("=== 源节点 3.10.1 元素 ===");
            for (int i = 0; i < sourceSection.getAllElements().size(); i++) {
                IBodyElement e = sourceSection.getAllElements().get(i);
                if (e instanceof XWPFParagraph) {
                    String text = ((XWPFParagraph) e).getText();
                    System.out.println("[" + i + "] " + text.substring(0, Math.min(50, text.length())));
                }
            }
            
            System.out.println("\n=== 目标节点 3.4 的范围 ===");
            System.out.println("targetSection startIndex: " + targetSection.getStartIndex());
            System.out.println("targetSection endIndex: " + targetSection.getEndIndex());
            System.out.println("targetSection headingText: " + targetSection.getHeadingText());
            System.out.println("targetSection children: " + targetSection.getChildren().size());
            
            // 找到目标节点最后一个元素的索引
            int lastIndex = -1;
            for (IBodyElement e : targetSection.getAllElements()) {
                int idx = targetDoc.getBodyElements().indexOf(e);
                if (idx > lastIndex) lastIndex = idx;
            }
            System.out.println("targetSection last element index in bodyElements: " + lastIndex);
            System.out.println("targetSection allElements size: " + targetSection.getAllElements().size());
            
            if (!targetSection.getAllElements().isEmpty()) {
                IBodyElement lastElement = targetSection.getAllElements().get(targetSection.getAllElements().size() - 1);
                System.out.println("targetSection last element class: " + lastElement.getClass().getSimpleName());
                if (lastElement instanceof XWPFParagraph) {
                    System.out.println("targetSection last element text: " + ((XWPFParagraph) lastElement).getText());
                }
            }
            
            // 检查目标文档中3.4之后、3.5之前的元素
            System.out.println("\n=== 目标文档中3.4之后、3.5之前的段落 ===");
            for (int i = 0; i < targetDoc.getParagraphs().size(); i++) {
                XWPFParagraph p = targetDoc.getParagraphs().get(i);
                String text = p.getText();
                if (text.contains("3.4") || text.contains("3.5") || text.contains("3.10.1")) {
                    System.out.println("[" + i + "] style=" + p.getStyle() + ", text=" + text.substring(0, Math.min(50, text.length())));
                }
            }
        }
    }
}
