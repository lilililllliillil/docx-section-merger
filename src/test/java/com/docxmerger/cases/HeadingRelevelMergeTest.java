package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 端到端回归：合并时“顶层短标签标题”（如 "2、输入要素描述"）应被下沉一级，
 * 在输出中成为 Heading2（子标题），而非最大的 Heading1，从而不再比真实深层章节更醒目。
 *
 * <p>关键背景：直接在源文档里把标题 {@code Heading1→Heading2} 是无效的——合并环节会用
 * {@code newLevel = 源层级 + levelDelta} 重新推导绝对层级，levelDelta 会反向抵消，
 * 输出层级不变。因此下沉必须由合并环节（{@code MergeExecutor} 的 levelDelta+1）完成。</p>
 */
class HeadingRelevelMergeTest {

    private static final Path WORK = Path.of("work/test-output/HeadingRelevelMergeTest");

    @org.junit.jupiter.api.BeforeAll
    static void setup() throws Exception {
        Files.createDirectories(WORK);
    }

    private static XWPFDocument makeTarget() throws Exception {
        XWPFDocument doc = new XWPFDocument();
        XWPFParagraph t1 = doc.createParagraph();
        CTP ctp = t1.getCTP();
        CTPPr ppr = ctp.addNewPPr();
        ppr.addNewPStyle().setVal("Heading1");
        ppr.addNewOutlineLvl().setVal(BigInteger.ZERO);
        t1.createRun().setText("1 引言");
        XWPFParagraph body = doc.createParagraph();
        body.createRun().setText("目标文档的引言正文。");
        return doc;
    }

    private static XWPFDocument makeSourceWithTopLevelShortLabel() throws Exception {
        XWPFDocument doc = new XWPFDocument();
        // 顶层短标签标题（被错误标成 Heading1）：顿号编号 + 重度 rPr
        XWPFParagraph h = doc.createParagraph();
        CTP ctp = h.getCTP();
        CTPPr ppr = ctp.addNewPPr();
        ppr.addNewPStyle().setVal("Heading1");
        ppr.addNewOutlineLvl().setVal(BigInteger.ZERO);
        XWPFRun r = h.createRun();
        r.setText("2、输入要素描述");
        r.setBold(true);
        r.setFontSize(18);
        XWPFParagraph body = doc.createParagraph();
        body.createRun().setText("输入要素描述的具体内容。");
        return doc;
    }

    @org.junit.jupiter.api.Test
    void mergedTopLevelShortLabelBecomesHeading2NotHeading1() throws Exception {
        Path targetPath = WORK.resolve("target.docx");
        Path sourcePath = WORK.resolve("source.docx");
        Path outPath = WORK.resolve("output.docx");

        try (XWPFDocument t = makeTarget()) {
            try (FileOutputStream fos = new FileOutputStream(targetPath.toFile())) {
                t.write(fos);
            }
        }
        try (XWPFDocument s = makeSourceWithTopLevelShortLabel()) {
            try (FileOutputStream fos = new FileOutputStream(sourcePath.toFile())) {
                s.write(fos);
            }
        }

        MergePlan plan = new MergePlan(targetPath, outPath);
        // 源文档里唯一标题 "2、输入要素描述" 在章节树中编号为 "1"（按树位置编号，非文本里的"2、"）。
        // 作为“1 引言”的同级插入；若该标题是顶层短标签，合并环节应额外下沉一级。
        plan.addRule(new MergeRule(sourcePath, "1", "1", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        XWPFDocument out;
        try (FileInputStream fis = new FileInputStream(outPath.toFile())) {
            out = new XWPFDocument(fis);
        }

        XWPFParagraph label = null;
        for (XWPFParagraph p : out.getParagraphs()) {
            if (p.getText() != null && p.getText().contains("输入要素描述")) {
                label = p;
                break;
            }
        }
        assertNotNull(label, "输出应包含 '2、输入要素描述'");

        int level = HeadingDetector.detectHeadingLevel(label).orElse(-1);
        assertEquals(2, level,
                "被错误标成顶层的短标签标题合并后应下沉为 Heading2，而非最大的 Heading1");
        assertTrue(HeadingDetector.isRealHeading(label),
                "下沉后仍应是真实标题（结构性不塌缩，子内容可正常提取）");
        // 重编号后文本仍保留标签关键词
        assertTrue(label.getText().contains("输入要素描述"), "标签文本应保留");

        out.close();
    }
}
