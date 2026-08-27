package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import java.io.FileInputStream;
import java.nio.file.Path;

public class DiagnoseTree {
    public static void main(String[] args) throws Exception {
        String[] files = {
            TestFiles.output("TC03_child_h3_with_subtree.docx").toString(),
            TestFiles.output("TC07_sibling_h1_level.docx").toString(),
        };
        
        for (String file : files) {
            System.out.println("\n==========================================");
            System.out.println("文件: " + file);
            System.out.println("==========================================");
            
            try (FileInputStream fis = new FileInputStream(file)) {
                XWPFDocument doc = new XWPFDocument(fis);
                SectionNode root = SectionTreeBuilder.build(doc);
                printNode(root, 0);
            }
        }
    }
    
    private static void printNode(SectionNode node, int indent) {
        String prefix = "  ".repeat(indent);
        for (SectionNode child : node.getChildren()) {
            System.out.println(prefix + child.getSectionNumber() + " [level=" + child.getHeadingLevel() + "] " + 
                child.getHeadingText() + " (children=" + child.getChildren().size() + ")");
            printNode(child, indent + 1);
        }
    }
}
