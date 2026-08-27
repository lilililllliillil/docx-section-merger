package com.docxmerger.cases;

import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.util.TestOutput;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;

import java.io.File;
import java.io.FileOutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 盲区补全验证：脚注 / 尾注 / 批注 / 页眉页脚 在章节合并后是否随内容一起保留。
 *
 * 夹具用「直接构造 OOXML 部件」方式生成，避免依赖 POI 高层脚注/批注 API 的版本差异。
 */
public class BlindSpotsMergeTest {

    private static final String CLASS = "BlindSpotsMergeTest";
    private static final String NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships";

    @Test
    public void footnoteEndnoteCommentHeaderSurviveMerge() throws Exception {
        Path dir = TestOutput.file(CLASS, "_tmp").getParent();
        File source = dir.resolve("source.docx").toFile();
        File target = dir.resolve("target.docx").toFile();
        Path out = TestOutput.file(CLASS, "merged.docx");

        writeDocx(source, sourceParts());
        writeDocx(target, targetParts());

        MergePlan plan = new MergePlan();
        plan.setTargetFile(target.toPath());
        plan.setOutputFile(out);
        plan.addRule(new MergeRule(source.toPath(), "1", "1", MergeRule.InsertMode.CHILD));
        MergeExecutor.execute(plan);
        dumpParts(out);

        // 脚注定义与引用保留
        String fnXml = partText(out, ".*/footnotes\\.xml");
        assertNotNull(fnXml, "应生成 footnotes 部件");
        assertTrue(fnXml.contains("脚注内容"), "脚注定义应随内容转移");
        String fnRefId = bodyFootnoteRefId(out);
        assertNotNull(fnRefId, "body 中应存在脚注引用");
        assertTrue(fnXml.contains("w:id=\"" + fnRefId + "\""),
            "脚注引用 id=" + fnRefId + " 应在 footnotes 部件有对应定义（引用有效）");

        // 尾注
        String enXml = partText(out, ".*/endnotes\\.xml");
        assertNotNull(enXml, "应生成 endnotes 部件");
        assertTrue(enXml.contains("尾注内容"), "尾注定义应随内容转移");

        // 批注
        String cmXml = partText(out, ".*/comments\\.xml");
        assertNotNull(cmXml, "应生成 comments 部件");
        assertTrue(cmXml.contains("批注内容"), "批注定义应随内容转移");

        // 页眉（HeaderFooterTransfer 用 makeUniquePartName 加 _mNNNN 后缀避免重名）
        String hdrXml = partText(out, ".*/header[^/]*\\.xml");
        assertNotNull(hdrXml, "应转移页眉部件");
        assertTrue(hdrXml.contains("源页眉"), "页眉内容应随内容转移");

        System.out.println("[BlindSpotsMergeTest] 脚注/尾注/批注/页眉 合并后均保留 ✓  -> " + out);
    }

    private String bodyFootnoteRefId(Path out) throws Exception {
        String docXml = partText(out, ".*/word/document\\.xml");
        assertNotNull(docXml, "输出应包含 document.xml");
        Matcher m = Pattern.compile("w:footnoteReference\\b[^>]*?w:id=\"(-?\\d+)\"").matcher(docXml);
        return m.find() ? m.group(1) : null;
    }

    private String partText(Path out, String partPattern) throws Exception {
        Pattern p = Pattern.compile(partPattern);
        try (OPCPackage pkg = OPCPackage.open(out.toFile(), PackageAccess.READ)) {
            for (PackagePart part : pkg.getParts()) {
                if (p.matcher(part.getPartName().getName()).matches()) {
                    return new String(part.getInputStream().readAllBytes(), StandardCharsets.UTF_8);
                }
            }
        }
        return null;
    }

    private void dumpParts(Path out) throws Exception {
        try (OPCPackage pkg = OPCPackage.open(out.toFile(), PackageAccess.READ)) {
            System.out.println("[诊断] 输出部件:");
            for (PackagePart part : pkg.getParts()) {
                System.out.println("   " + part.getPartName().getName());
            }
        }
    }

    // ===================== 夹具构造 =====================

    private Map<String, String> sourceParts() {
        Map<String, String> m = new LinkedHashMap<>();
        m.put("[Content_Types].xml", contentTypes());
        m.put("_rels/.rels", relsRoot());
        m.put("word/document.xml", W("<w:document xmlns:w=\"" + NS_W + "\" xmlns:r=\"" + NS_R + "\">"
            + "<w:body>"
            + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>1. 源章节一</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t xml:space=\"preserve\">这是一段包含多种引用的正文。</w:t></w:r>"
            + "<w:r><w:footnoteReference w:id=\"1\"/></w:r>"
            + "<w:r><w:endnoteReference w:id=\"1\"/></w:r>"
            + "<w:r><w:commentReference w:id=\"0\"/></w:r></w:p>"
            + "<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId5\"/></w:sectPr>"
            + "</w:body></w:document>"));
        m.put("word/_rels/document.xml.rels", W("<Relationships xmlns=\"" + NS_PKG + "\">"
            + "<Relationship Id=\"rId1\" Type=\"" + NS_R + "/styles\" Target=\"styles.xml\"/>"
            + "<Relationship Id=\"rId2\" Type=\"" + NS_R + "/footnotes\" Target=\"footnotes.xml\"/>"
            + "<Relationship Id=\"rId3\" Type=\"" + NS_R + "/endnotes\" Target=\"endnotes.xml\"/>"
            + "<Relationship Id=\"rId4\" Type=\"" + NS_R + "/comments\" Target=\"comments.xml\"/>"
            + "<Relationship Id=\"rId5\" Type=\"" + NS_R + "/header\" Target=\"header1.xml\"/>"
            + "</Relationships>"));
        m.put("word/styles.xml", stylesXml());
        m.put("word/numbering.xml", W("<w:numbering xmlns:w=\"" + NS_W + "\"></w:numbering>"));
        m.put("word/footnotes.xml", W("<w:footnotes xmlns:w=\"" + NS_W + "\">"
            + "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"
            + "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"
            + "<w:footnote w:id=\"1\"><w:p><w:r><w:t>脚注内容</w:t></w:r></w:p></w:footnote>"
            + "</w:footnotes>"));
        m.put("word/endnotes.xml", W("<w:endnotes xmlns:w=\"" + NS_W + "\">"
            + "<w:endnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>"
            + "<w:endnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>"
            + "<w:endnote w:id=\"1\"><w:p><w:r><w:t>尾注内容</w:t></w:r></w:p></w:endnote>"
            + "</w:endnotes>"));
        m.put("word/comments.xml", W("<w:comments xmlns:w=\"" + NS_W + "\">"
            + "<w:comment w:id=\"0\" w:author=\"审阅人\"><w:p><w:r><w:t>批注内容</w:t></w:r></w:p></w:comment>"
            + "</w:comments>"));
        m.put("word/header1.xml", W("<w:hdr xmlns:w=\"" + NS_W + "\"><w:p><w:r><w:t>源页眉</w:t></w:r></w:p></w:hdr>"));
        m.put("docProps/core.xml", W("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>"));
        m.put("docProps/app.xml", W("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"/>"));
        return m;
    }

    private Map<String, String> targetParts() {
        Map<String, String> m = new LinkedHashMap<>();
        m.put("[Content_Types].xml", contentTypes());
        m.put("_rels/.rels", relsRoot());
        m.put("word/document.xml", W("<w:document xmlns:w=\"" + NS_W + "\" xmlns:r=\"" + NS_R + "\">"
            + "<w:body>"
            + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>1. 目标章节一</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t>目标文档已有内容。</w:t></w:r></w:p>"
            + "</w:body></w:document>"));
        m.put("word/_rels/document.xml.rels", W("<Relationships xmlns=\"" + NS_PKG + "\">"
            + "<Relationship Id=\"rId1\" Type=\"" + NS_R + "/styles\" Target=\"styles.xml\"/>"
            + "</Relationships>"));
        m.put("word/styles.xml", stylesXml());
        return m;
    }

    private String contentTypes() {
        return W("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
            + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
            + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
            + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
            + "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
            + "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>"
            + "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/>"
            + "<Override PartName=\"/word/endnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml\"/>"
            + "<Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/>"
            + "<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>"
            + "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>"
            + "<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>"
            + "</Types>");
    }

    private String relsRoot() {
        return W("<Relationships xmlns=\"" + NS_PKG + "\">"
            + "<Relationship Id=\"rId1\" Type=\"" + NS_R + "/officeDocument\" Target=\"word/document.xml\"/>"
            + "<Relationship Id=\"rId2\" Type=\"" + NS_PKG + "/metadata/core-properties\" Target=\"docProps/core.xml\"/>"
            + "<Relationship Id=\"rId3\" Type=\"" + NS_PKG + "/metadata/extended-properties\" Target=\"docProps/app.xml\"/>"
            + "</Relationships>");
    }

    private String stylesXml() {
        return W("<w:styles xmlns:w=\"" + NS_W + "\">"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:pPr/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/>"
            + "<w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>"
            + "</w:styles>");
    }

    private static String W(String s) {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" + s;
    }

    private void writeDocx(File file, Map<String, String> parts) throws Exception {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(file))) {
            for (Map.Entry<String, String> e : parts.entrySet()) {
                zos.putNextEntry(new ZipEntry(e.getKey()));
                zos.write(e.getValue().getBytes(StandardCharsets.UTF_8));
                zos.closeEntry();
            }
        }
    }
}
