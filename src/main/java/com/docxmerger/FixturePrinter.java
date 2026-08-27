package com.docxmerger;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlCursor;

import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Path;
import java.nio.file.Paths;

/**
 * 生成项目目录下的实际测试文件 A.docx / B.docx，并打印其章节结构。
 * 结构与 DocxMergerVerificationTest 中使用的标准结构一致。
 */
public class FixturePrinter {

    static class SC {
        final String title, body; final int level;
        SC(String t, String b, int l) { title = t; body = b; level = l; }
    }

    public static void main(String[] args) throws Exception {
        // 在项目根目录运行（mvn -o exec:java 或 java -cp ...），fixtures 输出到 <项目根>/fixtures
        Path dir = Paths.get(System.getProperty("user.dir", "."), "fixtures");
        java.nio.file.Files.createDirectories(dir);

        Path a = dir.resolve("A.docx");
        Path b = dir.resolve("B.docx");

        createDoc(a, new SC[]{
                new SC("1. 第一章", "第一章正文段落", 1),
                new SC("1.1. 第一节", "第一节正文段落", 2),
                new SC("1.1.1. 第一小节", "第一小节正文段落", 3),
                new SC("1.1.2. 第二小节", "第二小节正文段落", 3),
                new SC("1.2. 第二节", "第二节正文段落", 2),
                new SC("2. 第二章", "第二章正文段落", 1),
                new SC("2.1. 第一节", "2.1第一节正文", 2),
                new SC("3. 第三章", "第三章正文段落", 1),
        });
        createDoc(b, new SC[]{
                new SC("1. 目标第一章", "目标第一章正文段落", 1),
                new SC("1.1. 目标第一节", "1.1正文段落", 2),
                new SC("2. 目标第二章", "目标第二章正文段落", 1),
                new SC("2.1. 目标第一节", "2.1正文段落", 2),
                new SC("2.1.1. 目标第一小节", "2.1.1正文段落", 3),
                new SC("2.1.2. 目标第二小节", "2.1.2正文段落", 3),
                new SC("2.2. 目标第二节", "2.2正文段落", 2),
                new SC("3. 目标第三章", "目标第三章正文段落", 1),
        });

        StringBuilder sb = new StringBuilder();
        try (XWPFDocument doc = new XWPFDocument(new java.io.FileInputStream(a.toFile()))) {
            sb.append("A.docx 章节结构:\n");
            sb.append(printWithBody(doc));
        }
        try (XWPFDocument doc = new XWPFDocument(new java.io.FileInputStream(b.toFile()))) {
            sb.append("\nB.docx 章节结构:\n");
            sb.append(printWithBody(doc));
        }
        System.out.println(sb);
        try (java.io.FileWriter w = new java.io.FileWriter(dir.resolve("structure.txt").toFile())) {
            w.write(sb.toString());
        }
        System.out.println("\n已生成: " + a + "\n已生成: " + b);
    }

    private static String printWithBody(XWPFDocument doc) {
        SectionNode root = SectionTreeBuilder.build(doc);
        StringBuilder sb = new StringBuilder();
        printNode(root, sb, 0);
        return sb.toString();
    }

    private static void printNode(SectionNode n, StringBuilder sb, int indent) {
        String pad = "  ".repeat(indent);
        if (n.getHeadingLevel() > 0) {
            String body = n.getDirectBodyElements().stream()
                    .filter(e -> e instanceof XWPFParagraph)
                    .map(e -> ((XWPFParagraph) e).getText().trim())
                    .filter(t -> !t.isEmpty())
                    .findFirst().orElse("");
            sb.append(pad).append(n.getSectionNumber()).append(" ")
                    .append(n.getHeadingText())
                    .append(" [H").append(n.getHeadingLevel()).append("]");
            if (!body.isEmpty()) sb.append(" → 正文: \"").append(trunc(body)).append("\"");
            sb.append("\n");
        }
        for (SectionNode c : n.getChildren()) printNode(c, sb, indent + 1);
    }

    private static String trunc(String s) {
        return s.length() <= 20 ? s : s.substring(0, 20) + "...";
    }

    private static void createDoc(Path path, SC[] contents) throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            for (SC sc : contents) {
                XWPFParagraph p = doc.createParagraph();
                p.createRun().setText(sc.title);
                p.setStyle("Heading" + sc.level);
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
                if (!ctp.isSetPPr()) ctp.addNewPPr();
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber ol =
                        pPr.isSetOutlineLvl() ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
                ol.setVal(BigInteger.valueOf(sc.level - 1));
                if (sc.body != null && !sc.body.isEmpty()) {
                    XWPFParagraph bp = doc.createParagraph();
                    bp.createRun().setText(sc.body);
                }
            }
            try (FileOutputStream fos = new FileOutputStream(path.toFile())) {
                doc.write(fos);
            }
        }
    }
}
