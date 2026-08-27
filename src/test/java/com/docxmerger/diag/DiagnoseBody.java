package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlCursor;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;

import java.io.FileInputStream;

public class DiagnoseBody {
    private static final String DOC3 = TestFiles.DOC3;

    public static void main(String[] args) throws Exception {
        try (FileInputStream fis = new FileInputStream(DOC3);
             XWPFDocument doc = new XWPFDocument(fis)) {

            System.out.println("=== 3.docx bodyElements vs CTBody XML ===");
            System.out.println("bodyElements size: " + doc.getBodyElements().size());

            CTBody body = doc.getDocument().getBody();
            XmlCursor cursor = body.newCursor();

            int pCount = 0;
            int tblCount = 0;
            int otherCount = 0;

            if (cursor.toFirstChild()) {
                do {
                    String name = cursor.getName() != null ? cursor.getName().getLocalPart() : "null";
                    if ("p".equals(name)) {
                        pCount++;
                    } else if ("tbl".equals(name)) {
                        tblCount++;
                    } else {
                        otherCount++;
                        System.out.println("Other element: " + name);
                    }
                } while (cursor.toNextSibling());
            }
            cursor.dispose();

            System.out.println("CTBody <w:p> count: " + pCount);
            System.out.println("CTBody <w:tbl> count: " + tblCount);
            System.out.println("CTBody other count: " + otherCount);
            System.out.println("CTBody total children: " + (pCount + tblCount + otherCount));
        }
    }
}
