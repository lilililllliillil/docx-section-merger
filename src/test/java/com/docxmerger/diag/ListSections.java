package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import java.io.FileInputStream;
import java.nio.file.Path;

public class ListSections {
    public static void main(String[] args) throws Exception {
        String[] files = {TestFiles.DOC3, TestFiles.DOC4};
        for (String file : files) {
            System.out.println("\n========== " + Path.of(file).getFileName() + " ==========");
            try (FileInputStream fis = new FileInputStream(file);
                 XWPFDocument doc = new XWPFDocument(fis)) {
                SectionNode root = SectionTreeBuilder.build(doc);
                System.out.println(root.toTreeString(0));
            }
        }
    }
}
