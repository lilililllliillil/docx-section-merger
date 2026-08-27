package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.poi.wp.usermodel.HeaderFooterType;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 流式合并页眉/页脚验证测试。
 *
 * <p><b>背景与目的：</b>合并日志里常见 {@code Skipped invalid entry /word/header1.xml} 等警告，
 * 怀疑流式片段会丢失页眉/页脚。本测试验证<b>最终合并产物</b>是否真的含源文档的页眉/页脚部件，
 * 以判定这是「真丢失」还是「极简临时片段打开时的良性噪声」（{@code HeaderFooterTransfer}
 * 基于<b>原始源 OPC 包</b>而非极简片段，已无条件把 header/footer 部件转入目标包）。</p>
 *
 * <p>章节号用多层级（"1.1"/"2.1"），与真实文档一致——定位器对多层级编号保留结尾句号，
 * 单层 "1." 提取出的 number 为 "1"（无句号）。</p>
 */
public class StreamingHeaderFooterTest {

    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    private static final String HDR_MARKER = "源页眉标记XYZ";
    private static final String FTR_MARKER = "源页脚标记XYZ";

    /** 构造带页眉/页脚的源：章节 "1.1 第一章"。 */
    private Path writeSourceWithHeaderFooter(@TempDir Path dir) throws Exception {
        Path src = dir.resolve("hf-source.docx");
        try (XWPFDocument d = new XWPFDocument()) {
            XWPFHeader header = d.createHeader(HeaderFooterType.DEFAULT);
            header.createParagraph().createRun().setText(HDR_MARKER);
            XWPFFooter footer = d.createFooter(HeaderFooterType.DEFAULT);
            footer.createParagraph().createRun().setText(FTR_MARKER);

            XWPFParagraph h = d.createParagraph();
            h.setStyle("Heading1");
            h.createRun().setText("1.1 第一章");

            XWPFParagraph body = d.createParagraph();
            body.createRun().setText("这是第一章正文。");

            XWPFParagraph sub = d.createParagraph();
            sub.setStyle("Heading2");
            sub.createRun().setText("1.1.1 子节说明");

            d.write(Files.newOutputStream(src));
        }
        return src;
    }

    /** 构造目标：章节 "2.1 目标章"。 */
    private Path writeTarget(@TempDir Path dir) throws Exception {
        Path tgt = dir.resolve("hf-target.docx");
        try (XWPFDocument d = new XWPFDocument()) {
            XWPFParagraph h = d.createParagraph();
            h.setStyle("Heading1");
            h.createRun().setText("2.1 目标章");
            d.write(Files.newOutputStream(tgt));
        }
        return tgt;
    }

    /** 扫描产物包内所有 header 与 footer 部件，看是否含指定标记文本。 */
    private static boolean outputContainsHdrFtrMarker(Path out, String marker) throws Exception {
        try (OPCPackage pkg = OPCPackage.open(out.toFile())) {
            for (PackagePart part : pkg.getParts()) {
                String name = part.getPartName().getName();
                if (name.contains("/header") || name.contains("/footer")) {
                    try (InputStream is = part.getInputStream()) {
                        String xml = new String(is.readAllBytes(), StandardCharsets.UTF_8);
                        if (xml.contains(marker)) return true;
                    }
                }
            }
        }
        return false;
    }

    /** 统计产物包内 header/footer 部件数。 */
    private static int countHdrFtrParts(Path out) throws Exception {
        int n = 0;
        try (OPCPackage pkg = OPCPackage.open(out.toFile())) {
            for (PackagePart part : pkg.getParts()) {
                String name = part.getPartName().getName();
                if (name.contains("/header") || name.contains("/footer")) n++;
            }
        }
        return n;
    }

    @Test
    @DisplayName("端到端合并（流式路径）：源页眉页脚部件应进入最终产物")
    public void testMergeRetainsHeaderFooter(@TempDir Path dir) throws Exception {
        Path src = writeSourceWithHeaderFooter(dir);
        Path tgt = writeTarget(dir);
        Path out = dir.resolve("hf-merged.docx");

        MergePlan plan = new MergePlan();
        plan.setTargetFile(tgt);
        plan.setOutputFile(out);
        plan.addRule(new MergeRule(src, "1.1", "2.1", MergeRule.InsertMode.SIBLING));

        MergeExecutor.execute(plan);

        assertTrue(Files.isRegularFile(out), "合并产物未生成");
        int parts = countHdrFtrParts(out);
        boolean hdr = outputContainsHdrFtrMarker(out, HDR_MARKER);
        boolean ftr = outputContainsHdrFtrMarker(out, FTR_MARKER);
        System.out.println("[页眉页脚·端到端] 产物 header/footer 部件数=" + parts
                + ", 含页眉标记=" + hdr + ", 含页脚标记=" + ftr);

        assertTrue(parts >= 1, "最终产物应含至少一个 header/footer 部件（HeaderFooterTransfer 已转入）");
        assertTrue(hdr, "最终产物应含源的页眉内容『" + HDR_MARKER + "』");
        assertTrue(ftr, "最终产物应含源的页脚内容『" + FTR_MARKER + "』");

        // 体结构正确性不被破坏
        try (XWPFDocument o = new XWPFDocument(OPCPackage.open(out.toFile()))) {
            List<XWPFParagraph> paras = o.getParagraphs();
            boolean hasSection = paras.stream()
                    .anyMatch(p -> p.getText() != null && p.getText().contains("第一章"));
            assertTrue(hasSection, "合并产物应包含被合并的『第一章』（标题文本保留）");
        }
    }
}
