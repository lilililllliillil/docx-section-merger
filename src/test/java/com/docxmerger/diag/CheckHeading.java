package com.docxmerger.diag;
import com.docxmerger.TestFiles;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;

import java.io.FileInputStream;
import java.util.List;

public class CheckHeading {
    public static void main(String[] args) throws Exception {
        String doc4 = TestFiles.DOC4;
        
        try (FileInputStream fis = new FileInputStream(doc4);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionNode root = SectionTreeBuilder.build(doc);
            SectionNode node22 = root.findByNumber("2.2");
            if (node22 == null) {
                System.out.println("2.2 未找到");
                return;
            }
            
            XWPFParagraph para = node22.getHeadingParagraph();
            System.out.println("标题文本: '" + para.getText() + "'");
            System.out.println("样式ID: '" + para.getStyle() + "'");
            System.out.println("Runs数量: " + para.getRuns().size());
            
            for (int i = 0; i < para.getRuns().size(); i++) {
                XWPFRun run = para.getRuns().get(i);
                String text = run.getText(0);
                System.out.println("  Run[" + i + "]: '" + text + "'");
            }
            
            // 检查 outlineLvl
            if (para.getCTP().getPPr() != null && para.getCTP().getPPr().getOutlineLvl() != null) {
                System.out.println("outlineLvl: " + para.getCTP().getPPr().getOutlineLvl().getVal());
            } else {
                System.out.println("outlineLvl: null");
            }
            
            // 检查 pStyle
            if (para.getCTP().getPPr() != null && para.getCTP().getPPr().getPStyle() != null) {
                System.out.println("pStyle: '" + para.getCTP().getPPr().getPStyle().getVal() + "'");
            } else {
                System.out.println("pStyle: null");
            }
            
            // 检查 XML 结构
            System.out.println("CTP XML: " + para.getCTP().xmlText().substring(0, Math.min(200, para.getCTP().xmlText().length())));
        }
    }
}
