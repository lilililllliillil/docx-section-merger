package com.docxmerger.diag;

import com.docxmerger.util.HeadingNumberingFixer;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTNumPr;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.regex.Pattern;

public class ApplyFixerTest {
    private static final Pattern HEADING_NUMBER = Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?(?:\\s|$|(?=\\D))");

    @Test
    void applyFixerToMerged() throws Exception {
        // 诊断测试：依赖本机大文件，文件不存在时自动跳过（-Dtest.fixerIn=<路径>）
        String inStr = System.getProperty("test.fixerIn", "");
        org.junit.jupiter.api.Assumptions.assumeTrue(!inStr.isEmpty() && Files.exists(Paths.get(inStr)),
                "跳过：需要本机合并产物 docx（-Dtest.fixerIn=<路径>）");
        Path in = Paths.get(inStr);
        Path out = Paths.get("target/bigfile-merge-spec-2to4_fixer.docx");
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(in.toFile()))) {
            System.out.println("Before fixer:");
            dumpHeadings(doc);
            HeadingNumberingFixer.fix(doc);
            System.out.println("\nAfter fixer:");
            dumpHeadings(doc);
            try (FileOutputStream fos = new FileOutputStream(out.toFile())) {
                doc.write(fos);
            }
            System.out.println("Saved: " + out);
        }
    }

    private static void dumpHeadings(XWPFDocument doc) {
        int i = 0;
        for (XWPFParagraph p : doc.getParagraphs()) {
            String t = p.getText();
            if (!HEADING_NUMBER.matcher(t.trim()).find()) continue;
            CTP ctp = p.getCTP();
            CTPPr pPr = ctp.getPPr();
            String style = pPr != null && pPr.isSetPStyle() ? pPr.getPStyle().getVal() : "";
            String numId = "";
            if (pPr != null && pPr.isSetNumPr()) {
                CTNumPr np = pPr.getNumPr();
                if (np.isSetNumId()) numId = np.getNumId().getVal().toString();
            }
            System.out.printf("[%d] style=%-4s numId=%-4s text=%s%n", i, style, numId, t.substring(0, Math.min(60, t.length())));
            i++;
        }
    }
}
