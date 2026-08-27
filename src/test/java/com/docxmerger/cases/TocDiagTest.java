package com.docxmerger.cases;

import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.nio.file.Paths;
import java.util.Optional;

public class TocDiagTest {
    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    void diag() throws Exception {
        // 诊断测试：依赖本机真实文件，文件不存在时自动跳过（-Dtest.toc=<路径>）
        String f = System.getProperty("test.toc", "");
        org.junit.jupiter.api.Assumptions.assumeTrue(!f.isEmpty() && java.nio.file.Files.exists(Paths.get(f)),
                "跳过：需要本机 docx 文件（-Dtest.toc=<路径>）");
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(Paths.get(f).toFile()))) {
            int n = 0;
            for (XWPFParagraph p : doc.getParagraphs()) {
                String text = p.getText() == null ? "" : p.getText().trim();
                String style = p.getStyle();
                Optional<Integer> lvl = HeadingDetector.detectHeadingLevel(p);
                // 仅关注编号/章节/目录相关的段落
                if (lvl.isPresent() || (text.length() > 0 && (text.contains("目录") || text.matches("^第.+章.*") || text.matches("^\\d+(\\.\\d+)*.*")))) {
                    String lead = text.length() > 34 ? text.substring(0, 34) : text;
                    System.out.printf("LVL=%s style=%s text='%s'%n",
                            lvl.isPresent() ? lvl.get() : "-", style, lead.replace("\n", " "));
                    n++;
                }
                if (n > 90) break;
            }
            System.out.println("=== printed " + n + " paragraphs ===");
        }
    }
}
