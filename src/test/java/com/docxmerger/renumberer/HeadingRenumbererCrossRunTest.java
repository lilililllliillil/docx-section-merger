package com.docxmerger.renumberer;

import org.apache.poi.xwpf.usermodel.*;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.math.BigInteger;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;

/**
 * HeadingRenumberer 跨 run 替换回归测试。
 *
 * 真实文档中，标题编号常被拆分到多个 run（例如自动编号 "3.11" 拆为 run0="3."、run1="11 ..."）。
 * 旧实现只替换起点 run 并把 replaced=true，从不清除后续 run 中的旧数字，导致残留
 * （如期望 "1." 却得到 "12."）。本测试覆盖跨 2 个 / 3 个 run、文件持久化、以及单 run 回归。
 */
public class HeadingRenumbererCrossRunTest {

    /** 创建一个标题段落，并把标题文本按 runTexts 拆分到多个 run（模拟编号跨 run） */
    private XWPFParagraph addHeading(XWPFDocument doc, String[] runTexts, int level) {
        XWPFParagraph p = doc.createParagraph();
        for (String t : runTexts) {
            XWPFRun run = p.createRun();
            run.setText(t);
        }
        p.setStyle("Heading" + level);
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
        if (!ctp.isSetPPr()) {
            ctp.addNewPPr();
        }
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr pPr = ctp.getPPr();
        org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber outlineLvl;
        if (pPr.isSetOutlineLvl()) {
            outlineLvl = pPr.getOutlineLvl();
        } else {
            outlineLvl = pPr.addNewOutlineLvl();
        }
        outlineLvl.setVal(BigInteger.valueOf(level - 1));
        return p;
    }

    @Test
    @DisplayName("跨 run(2个): 编号 '2.2' 拆为 run0='2.'+run1='2'，重编号后应为 '1.' 且不残留 '2.2'")
    public void testCrossRunTwoRuns() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            // 编号 "2.2" 被拆为 run0="2." + run1="2"，其后 run2=". 项目建设内容"
            addHeading(doc, new String[]{"2.", "2", ". 项目建设内容"}, 1);
            doc.createParagraph().createRun().setText("正文段落");

            HeadingRenumberer.renumber(doc);

            XWPFParagraph heading = doc.getParagraphs().get(0);
            assertEquals("1. 项目建设内容", heading.getText(),
                "跨 2 run 重编号后标题文本应正确");
            assertFalse(heading.getText().contains("2.2"),
                "不应残留旧编号 2.2（旧实现会残留成 12.）");
        }
    }

    @Test
    @DisplayName("跨 run(3个): 编号 '1.2' 拆为 run0='1'+run1='.'+run2='2'，重编号后应为 '1.1' 且不残留 '1.2'")
    public void testCrossRunThreeRuns() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            // 先放一个一级标题作为父章节，使二级标题编号为 1.1
            addHeading(doc, new String[]{"1 前言"}, 1);
            // 二级标题，编号 "1.2" 被拆为 "1" + "." + "2"
            XWPFParagraph h2 = addHeading(doc, new String[]{"1", ".", "2", " 章节标题"}, 2);
            doc.createParagraph().createRun().setText("正文段落");

            HeadingRenumberer.renumber(doc);

            assertEquals("1.1 章节标题", h2.getText(),
                "跨 3 run 重编号后标题文本应正确");
            assertFalse(h2.getText().contains("1.2"),
                "不应残留旧编号 1.2（旧实现会残留成 11. 之类）");
        }
    }

    @Test
    @DisplayName("持久化: 写入文件并重新打开后，跨 run 编号仍正确（真正产出正确文件）")
    public void testCrossRunPersistedToFile(@TempDir Path tempDir) throws Exception {
        Path out = tempDir.resolve("crossrun.docx");
        try (XWPFDocument doc = new XWPFDocument()) {
            // 编号 "3.4" 拆为 run0="3." + run1="4"，其后 run2=". 运行环境"
            addHeading(doc, new String[]{"3.", "4", ". 运行环境"}, 1);
            doc.createParagraph().createRun().setText("正文内容");
            HeadingRenumberer.renumber(doc);
            try (FileOutputStream fos = new FileOutputStream(out.toFile())) {
                doc.write(fos);
            }
        }
        // 重新打开，验证落盘后的内容正确（模拟“真正产出正确文件”）
        try (FileInputStream fis = new FileInputStream(out.toFile());
             XWPFDocument reloaded = new XWPFDocument(fis)) {
            XWPFParagraph heading = reloaded.getParagraphs().get(0);
            assertEquals("1. 运行环境", heading.getText());
            assertFalse(heading.getText().contains("3.4"));
        }
    }

    @Test
    @DisplayName("单 run 回归: 编号未跨 run 时，重编号逻辑不受影响")
    public void testSingleRunStillWorks() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            addHeading(doc, new String[]{"1 前言"}, 1);
            XWPFParagraph h2 = addHeading(doc, new String[]{"5.1 概述"}, 2);
            doc.createParagraph().createRun().setText("正文段落");

            HeadingRenumberer.renumber(doc);

            assertEquals("1.1 概述", h2.getText(),
                "单 run 重编号应与原实现一致");
        }
    }
}
