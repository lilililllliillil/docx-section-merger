package com.docxmerger.cases;

import com.docxmerger.extractor.StreamingSourceExtractor;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.zip.ZipFile;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 流式片段媒体保留测试 —— 验证 Route A/B 之后，被合并章节里的图片在<b>流式抽取</b>与
 * <b>端到端合并</b>两条路径上都真正带进产物，而不会被"极简片段 docx"丢弃。
 *
 * <p>背景：合并日志里常见 {@code Skipped invalid entry /word/media/image*.png} 警告。本测试
 * 证明该警告是无害噪声（片段的 document.xml.rels 复制了源全部媒体关系，但只打包了片段实际
 * 引用的少数媒体；POI 打开极简包时对"未打包的其余媒体关系"报跳过），而被合并章节引用的图片
 * 确实保留。</p>
 *
 * <p>注意：章节号用多层级（如 "1.1"/"2.1"），与真实文档一致——定位器对多层级编号保留结尾句号，
 * 单层 "1." 提取出的 number 为 "1"（无句号），故测试统一用多层级号。</p>
 */
public class StreamingImageRetentionTest {

    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    /** 构造含图的源：章节 "1.1 第一章含图" 内含一张 PNG 图片 + 子节 "1.1.1 子节"。 */
    private Path writeSourceWithImage(@TempDir Path dir) throws Exception {
        Path src = dir.resolve("img-source.docx");
        try (XWPFDocument d = new XWPFDocument()) {
            XWPFParagraph h = d.createParagraph();
            h.setStyle("Heading1");
            h.createRun().setText("1.1 第一章含图");

            XWPFParagraph body = d.createParagraph();
            body.createRun().setText("这是一段正文，下面跟着一张示意图。");

            XWPFParagraph pic = d.createParagraph();
            XWPFRun r = pic.createRun();
            r.setText("图1 示意图：");
            r.addPicture(new ByteArrayInputStream(makePng()),
                    XWPFDocument.PICTURE_TYPE_PNG, "diagram.png", 200, 120);

            XWPFParagraph sub = d.createParagraph();
            sub.setStyle("Heading2");
            sub.createRun().setText("1.1.1 子节说明");

            d.write(Files.newOutputStream(src));
        }
        return src;
    }

    /** 构造目标：章节 "2.1 目标章"。 */
    private Path writeTarget(@TempDir Path dir) throws Exception {
        Path tgt = dir.resolve("img-target.docx");
        try (XWPFDocument d = new XWPFDocument()) {
            XWPFParagraph h = d.createParagraph();
            h.setStyle("Heading1");
            h.createRun().setText("2.1 目标章");
            d.write(Files.newOutputStream(tgt));
        }
        return tgt;
    }

    /** 生成一张最小有效 PNG（彩色 4x4），避免硬编码二进制。 */
    private static byte[] makePng() throws Exception {
        BufferedImage img = new BufferedImage(4, 4, BufferedImage.TYPE_INT_RGB);
        for (int y = 0; y < 4; y++)
            for (int x = 0; x < 4; x++)
                img.setRGB(x, y, ((x * 40 + y * 10) << 16) | ((x + y) * 30 << 8) | (x * 20 + y * 5));
        ByteArrayOutputStream bos = new ByteArrayOutputStream();
        ImageIO.write(img, "png", bos);
        return bos.toByteArray();
    }

    /** 统计 docx 包内 media 部件数量（直接看 OPC 包，最稳）。 */
    private static int countMediaParts(Path docx) throws Exception {
        int n = 0;
        try (ZipFile zf = new ZipFile(docx.toFile())) {
            var e = zf.entries();
            while (e.hasMoreElements()) {
                if (e.nextElement().getName().startsWith("word/media/")) n++;
            }
        }
        return n;
    }

    /** 把 XWPFDocument 落盘以便按 ZIP 统计 media 部件。 */
    private static Path extractFragmentToTemp(XWPFDocument doc, Path dir) throws Exception {
        Path p = dir.resolve("frag-" + System.nanoTime() + ".docx");
        doc.write(Files.newOutputStream(p));
        return p;
    }

    @Test
    @DisplayName("流式抽取：被合并章节的图片应随片段 docx 一起物化")
    public void testStreamingExtractRetainsImage(@TempDir Path dir) throws Exception {
        Path src = writeSourceWithImage(dir);

        // 直接走流式抽取（forceFullDoc=false 下的源路径）；多层级章节号 "1.1"
        XWPFDocument frag = StreamingSourceExtractor.extractSection(src, "1.1");
        assertNotNull(frag, "流式抽取应返回章节 1.1 的极简文档");

        // 片段包内应含至少 1 个 media 部件，且其关系可解析（getAllPictures 能拿到）
        int media = countMediaParts(extractFragmentToTemp(frag, dir));
        int pics = frag.getAllPictures().size();
        System.out.println("[图片保留·流式抽取] 片段 media 部件数=" + media
                + ", getAllPictures=" + pics);
        assertTrue(pics >= 1,
                "流式抽取的片段应保留被合并章节的图片（getAllPictures>=1），实际=" + pics);
        assertTrue(media >= 1, "片段包内应含 media 部件，实际=" + media);
    }

    @Test
    @DisplayName("端到端合并：被合并章节的图片应进入最终产物且能正常打开")
    public void testMergeRetainsImage(@TempDir Path dir) throws Exception {
        Path src = writeSourceWithImage(dir);
        Path tgt = writeTarget(dir);
        Path out = dir.resolve("img-merged.docx");

        MergePlan plan = new MergePlan();
        plan.setTargetFile(tgt);
        plan.setOutputFile(out);
        // 把源 "1.1 第一章含图" 作为兄弟节点插入到目标 "2.1 目标章" 之后
        plan.addRule(new MergeRule(src, "1.1", "2.1", MergeRule.InsertMode.SIBLING));

        MergeExecutor.execute(plan);

        assertTrue(Files.isRegularFile(out), "合并产物未生成");
        int media = countMediaParts(out);
        System.out.println("[图片保留·端到端] 产物 media 部件数=" + media);
        assertTrue(media >= 1,
                "端到端合并产物应含被合并章节的图片（word/media/*>=1），实际=" + media);

        // 产物能正常打开、图片可解析、且章节结构正确（图片未破坏文档）
        try (XWPFDocument o = new XWPFDocument(OPCPackage.open(out.toFile()))) {
            List<XWPFParagraph> paras = o.getParagraphs();
            boolean hasSection = paras.stream()
                    .anyMatch(p -> p.getText() != null && p.getText().contains("第一章含图"));
            assertTrue(hasSection, "合并产物应包含被合并的『第一章含图』（标题文本保留）");
            assertTrue(o.getAllPictures().size() >= 1,
                    "合并产物应能通过 POI 解析出图片（getAllPictures>=1）");
            System.out.println("[图片保留·端到端] 打开成功，getAllPictures="
                    + o.getAllPictures().size() + "，含『第一章含图』=" + hasSection);
        }
    }
}
