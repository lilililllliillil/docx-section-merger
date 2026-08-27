package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTbl;

import java.io.FileInputStream;

public class DiagnoseCursor {
    public static void main(String[] args) throws Exception {
        try (FileInputStream fis = new FileInputStream(TestFiles.DOC3);
             XWPFDocument doc = new XWPFDocument(fis)) {
            
            CTBody body = doc.getDocument().getBody();
            XmlCursor cursor = body.newCursor();
            
            System.out.println("=== CTBody 子元素类型检查 ===");
            if (cursor.toFirstChild()) {
                int count = 0;
                do {
                    XmlObject obj = cursor.getObject();
                    String name = obj.getClass().getName();
                    boolean isP = obj instanceof CTP;
                    boolean isTbl = obj instanceof CTTbl;
                    String tagName = cursor.getName() != null ? cursor.getName().getLocalPart() : "null";
                    
                    if (count < 10 || count > body.sizeOfPArray() + body.sizeOfTblArray() - 5) {
                        System.out.println("[" + count + "] class=" + name + 
                            ", instanceof CTP=" + isP + ", instanceof CTTbl=" + isTbl + 
                            ", tagName=" + tagName);
                    }
                    count++;
                } while (cursor.toNextSibling());
                System.out.println("总元素数: " + count);
            }
            cursor.dispose();
            
            System.out.println("\nbodyElements size: " + doc.getBodyElements().size());
        }
    }
}
