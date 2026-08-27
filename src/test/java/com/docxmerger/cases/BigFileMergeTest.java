package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;
import org.junit.jupiter.api.io.TempDir;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;

import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.util.concurrent.TimeUnit;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 大文件合并回归用例 —— 将桌面真实 2.docx(4780 章节) 合并到 4.docx。
 *
 * 与引擎逻辑回归(55/55 用例在 RealDocContentMergeTest 等)不同，本用例面向
 * "真实大文档 + 跨多规则 + 含范围区间"的端到端验证，主要给用户人工核对大文件合并结果用。
 *
 * 固定输出位置：<项目根>/work/bigfile-merge-2to4.docx
 *
 * 用例包含 3 条合并规则，规则文本与注释一一对应用户在 GUI 里的操作意图：
 *
 * 规则 1(同级插入，原 1.2 后移为 1.3)：
 *   将 2.docx 的 3.1.1.2.1 海易办移动端升级及其子章节插入到 4.docx 的 1.2 参考资料之前，
 *   插入后 1.2 后移变为 1.3，其余依次后延。正文随子章节一并插入。
 *
 * 规则 2(变子目录到末位，保留在 2.1 内)：
 *   将 2.docx 的 3.2.3.2.1 海易办业务大数据分析看板及其子章节插入到 4.docx 的 2.1
 *   项目建设目标之后(用 2.1.1 作 SIBLING 锚点，使其落到 2.1 所有现有子节点的后面)，
 *   正文随子章节一并插入。
 *
 * 规则 3(区间插入，源 76 节连续同级插入到 3.1 之后，原 3.2 后移为 3.78)：
 *   将 2.docx 的 3.2.1.2.2.8 租住非公共租赁住房提取住房公积金到 3.2.1.2.2.83
 *   职工死亡或者被宣告死亡提取住房公积金全部 76 个同级章节插入到 4.docx 的 3.1
 *   总体框架设计之后，正文随各子章节一并插入，规则与规则 1 类似。
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class BigFileMergeTest {
    private static final Path OUTPUT_PATH = Paths.get(
        "K:\\90_ws_a\\docx-section-merger\\work\\bigfile-merge-2to4.docx");
    private static final Path DESKTOP_2 = Paths.get(TestFiles.DOC2);
    private static final Path DESKTOP_4 = Paths.get(TestFiles.DOC4);

    // 2.docx 内部 zip 条目远超 POI 默认上限 1000，必须在打开前放宽限制（与 GUI 主入口一致）
    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    @Timeout(value = 20, unit = TimeUnit.MINUTES)
    @DisplayName("大文件合并 2.docx -> 4.docx: 3 条规则(同级/末位子/区间 76 节)")
    public void testMergeBigFile2to4(@TempDir Path tempDir) throws Exception {
        // 前置: 源/目标必须存在
        assertTrue(Files.isRegularFile(DESKTOP_2),
            "需要桌面 2.docx 源文件: " + DESKTOP_2);
        assertTrue(Files.isRegularFile(DESKTOP_4),
            "需要桌面 4.docx 目标文件: " + DESKTOP_4);

        // 先把目标复制到临时目录做合并(避免直接改原文件，也保证输出文件在固定位置)
        Path targetCopy = tempDir.resolve("4_work.docx");
        Files.copy(DESKTOP_4, targetCopy, StandardCopyOption.REPLACE_EXISTING);

        // 确保输出目录存在
        Files.createDirectories(OUTPUT_PATH.getParent());

        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetCopy);
        plan.setOutputFile(OUTPUT_PATH);

        // 规则 1: 2.docx 的 3.1.1.2.1 海易办移动端升级 同级插入到 4.docx 的 1.2 参考资料 之前
        //   期望: 新章节变成 1.2; 原 1.2 整体后移为 1.3; 后续章节依次后延
        plan.addRule(new MergeRule(
            DESKTOP_2, "3.1.1.2.1", "1.2", MergeRule.InsertMode.SIBLING));
        System.out.println("  规则 1(同级插入): 2.docx:3.1.1.2.1 -> 4.docx:1.2 (sibling)");

        // 规则 2: 2.docx 的 3.2.3.2.1 海易办业务大数据分析看板 变子目录插入到 4.docx 的 2.1 末位
        //   用 2.1.1 作 SIBLING 锚点 —— 当前 2.1 唯一子节点是 2.1.1 总体目标,
        //   这样新章节会落在 2.1 所有现有子节点的后面(变成 2.1.2),
        //   符合用户"应该位于 2.1 章节所有子节点的后面"的要求。
        plan.addRule(new MergeRule(
            DESKTOP_2, "3.2.3.2.1", "2.1.1", MergeRule.InsertMode.SIBLING));
        System.out.println("  规则 2(变子目录到 2.1 末位): 2.docx:3.2.3.2.1 -> 4.docx:2.1.1 (sibling)  "
            + "[插入后落到 2.1.2, 位于 2.1 现有子节点之后]");

        // 规则 3: 源 76 节区间(3.2.1.2.2.8 到 3.2.1.2.2.83)同级插入到 4.docx 的 3.1 之后
        //   手动展开为 76 条 SIBLING 规则(逆序 83→8)，插入后原 3.2 后移为 3.78。
        //   注意：MergeRule.parseList 在 Windows 路径 'C:\...' 下 indexOf(':') 会先命中盘符的
        //   'C:'，把路径当 sourceSection 解析，range 识别失败（见 parseList bug 待修）。
        //   逆序插入的原因：每条 SIBLING 规则都插在 3.1 之后、前一条之前，
        //   83 先插→3.2，82 再插→3.2 把它挤到 3.3…… 最终顺序为 8,9,...,83，正好是源序。
        int rangeCount = 0;
        for (int i = 83; i >= 8; i--) {
            plan.addRule(new MergeRule(
                DESKTOP_2, "3.2.1.2.2." + i, "3.1", MergeRule.InsertMode.SIBLING));
            rangeCount++;
        }
        System.out.println("  规则 3(区间 76 节同级插入): 2.docx:3.2.1.2.2.8-3.2.1.2.2.83 -> 4.docx:3.1 (sibling), "
            + "展开为 " + rangeCount + " 条");

        System.out.println("  总规则数: " + plan.getRules().size() + ", 源=" + DESKTOP_2.getFileName()
            + ", 目标=" + targetCopy.getFileName() + ", 输出=" + OUTPUT_PATH);

        // 执行合并
        long t0 = System.currentTimeMillis();
        MergeExecutor.execute(plan);
        long t1 = System.currentTimeMillis();
        System.out.println("  合并完成, 耗时 " + (t1 - t0) / 1000.0 + " s");

        // 验证: 固定路径的输出文件存在且非空
        assertTrue(Files.isRegularFile(OUTPUT_PATH),
            "合并结果文件未生成: " + OUTPUT_PATH);
        long size = Files.size(OUTPUT_PATH);
        assertTrue(size > 0, "合并结果文件为空: " + OUTPUT_PATH);
        System.out.println("  固定输出位置: " + OUTPUT_PATH + " (" + size + " bytes)");

        // ---- 回归断言：不涨章节 + 套用标准标题(N)样式 ----
        // 目标 4.docx 用 toc N 作为真实章节样式(toc 2=sid14, toc 3=sid9)，同时并行存在
        // 标准 HeadingN(Heading2=sid4, Heading3=sid5, 带 outlineLvl)。
        // 用户明确要求合并标题使用真正的“标题 N”样式，故此处断言标准 HeadingN(sid4/sid5)，
        // 而非套上目录样式 toc 2/toc 3。
        // 注意：用 CTP 直接读 pStyle/@w:val 与 outlineLvl，避免 POI 高层 getStyle() 对
        // 低层编辑过的 pPr 返回 null 的已知怪癖。
        try (XWPFDocument out = new XWPFDocument(OPCPackage.open(OUTPUT_PATH.toFile()))) {
            int topLevel = 0;
            XWPFParagraph hai = null, kanban = null, z1 = null, z83 = null;
            for (XWPFParagraph p : out.getParagraphs()) {
                int ol = outlineOf(p);
                String t = p.getText() == null ? "" : p.getText();
                if (ol == 0) topLevel++;
                if (t.contains("海易办移动端升级")) hai = p;
                if (t.contains("海易办业务大数据分析看板")) kanban = p;
                if (t.contains("租住非公共租赁住房提取住房公积金")) z1 = p;
                if (t.contains("职工死亡或者被宣告死亡提取住房公积金")) z83 = p;
            }
            // 目标原本只有 3 个章节(第一章/第二章/第三章) + 目录标题；合并不应新增任何顶层章节
            assertTrue(topLevel <= 6,
                "顶层章节数异常膨胀: topLevel=" + topLevel + "（应仅为目标原有章节，不应因合并新增）");

            assertNotNull(hai, "未找到插入的 '海易办移动端升级' 章节");
            assertEquals(1, outlineOf(hai), "海易办移动端升级 应为 2 级标题(outlineLvl=1)");
            assertEquals("4", pStyleOf(hai), "海易办移动端升级 应套用标准标题2样式(Heading2, sid=4)");

            assertNotNull(kanban, "未找到插入的 '海易办业务大数据分析看板' 章节");
            assertEquals(2, outlineOf(kanban), "看板 应为 3 级标题(outlineLvl=2)");
            assertEquals("5", pStyleOf(kanban), "看板 应套用标准标题3样式(Heading3, sid=5)");

            assertNotNull(z1, "未找到规则3区间首节 '租住非公共租赁住房提取住房公积金'");
            assertEquals(1, outlineOf(z1), "规则3区间节应为 2 级(outlineLvl=1)，不应膨胀为顶层");
            assertEquals("4", pStyleOf(z1), "规则3区间节应套用标准标题2样式(Heading2, sid=4)");

            assertNotNull(z83, "未找到规则3区间末节 '职工死亡或者被宣告死亡提取住房公积金'");
            assertEquals(1, outlineOf(z83), "规则3区间末节应为 2 级(outlineLvl=1)，不应膨胀为顶层");
            assertEquals("4", pStyleOf(z83), "规则3区间末节应套用标准标题2样式(Heading2, sid=4)");

            System.out.println("  [断言通过] 顶层章节数=" + topLevel
                + ", 海易办(outline=1,sid=4), 看板(outline=2,sid=5), 区间节(outline=1,sid=4)");
        }
        System.out.println("  请用 Word 打开核对以下关键位置:");
        System.out.println("    - 1.2 应为 海易办移动端升级; 原 1.2 参考资料 后移为 1.3");
        System.out.println("    - 2.1 项目建设目标 下应有 2.1.1 总体目标、2.1.2 海易办业务大数据分析看板 + 其子节点");
        System.out.println("    - 3.1 总体框架设计 之后应为 3.2~3.77 的 76 节 3.2.1.2.2.8 ~ .83 原文标题; 原 3.2 整体后移为 3.78");
    }

    /** 直接读 CTP 的 outlineLvl（避免 POI 高层 getStyle() 怪癖）。无则返回 -1。 */
    private static int outlineOf(XWPFParagraph p) {
        CTP ctp = p.getCTP();
        if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
            return ctp.getPPr().getOutlineLvl().getVal().intValue();
        }
        return -1;
    }

    /** 直接读 CTP 的 pStyle/@w:val。无则返回 null。 */
    private static String pStyleOf(XWPFParagraph p) {
        CTP ctp = p.getCTP();
        if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetPStyle()) {
            return ctp.getPPr().getPStyle().getVal();
        }
        return null;
    }
}
