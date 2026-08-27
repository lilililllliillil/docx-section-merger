package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlCursor;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;

import java.io.FileInputStream;

public class DiagnoseXml {
    public static void main(String[] args) throws Exception {
        try (FileInputStream fis = new FileInputStream(
                TestFiles.output("TC03_child_h3_with_subtree.docx").toString());
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            CTBody body = doc.getDocument().getBody();
            XmlCursor cursor = body.newCursor();
            
            System.out.println("=== TC03 输出文档 CTBody XML 结构 ===");
            if (cursor.toFirstChild()) {
                int pCount = 0;
                int tblCount = 0;
                int idx = 0;
                do {
                    String name = cursor.getName() != null ? cursor.getName().getLocalPart() : "null";
                    if ("p".equals(name)) {
                        String text = cursor.getObject().toString();
                        // 提取文本内容
                        String shortText = text.substring(0, Math.min(100, text.length())).replaceAll("\\s+", " ");
                        if (shortText.contains("3.10.1") || shortText.contains("3.5") || shortText.contains("3.6") || shortText.contains("3.7")) {
                            System.out.println("[" + idx + "] p=" + pCount + ", text=" + shortText);
                        }
                        pCount++;
                    } else if ("tbl".equals(name)) {
                        tblCount++;
                    }
                    idx++;
                } while (cursor.toNextSibling());
                System.out.println("总段落数: " + pCount + ", 总表格数: " + tblCount);
            }
            cursor.dispose();
        }
    }
}
