package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;
import org.junit.jupiter.api.io.TempDir;

import java.math.BigInteger;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.util.concurrent.TimeUnit;

import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTNumPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 大文件合并规格测试 —— 按用户指定的三条精确规则把桌面 2.docx 合并进 4.docx。
 *
 * 与 BigFileMergeTest（用的是别的源章节/区间）不同，本用例严格对应用户最新需求：
 *
 * 规则 1（前插，变 1.2）：将 2.docx 的 3.1.1.2.1 海易办移动端升级 + 子章节，
 *   插入到 4.docx 的 1.2 参考资料【之前】；插入后新章节变为 1.2，原 1.2 后移为 1.3。
 *   实现：SIBLING 锚点取 1.2 的上一个同级 1.1（SIBLING 模式固定插到目标整棵子树之后，
 *   因此要“前插”必须用上一个同级作锚点）。
 *
 * 规则 2（后插到 2.1 末位）：将 2.docx 的 3.1.1.2.4 统一通知 + 子章节，
 *   插入到 4.docx 的 2.1 项目建设目标【之后】，且位于 2.1 所有子节点（2.1.1 总体目标）之后。
 *   实现：SIBLING 锚点取 2.1 本身（插到 2.1 整棵子树之后 → 成为下一个同级章节 2.2）。
 *
 * 规则 3（后插 11 节，变 3.2~3.12）：将 2.docx 的 3.2.1.2.1.6.1 企业上市合法合规信息核查
 *   到 3.2.1.2.1.6.11 企业人员住房公积金缴存信息核查（共 11 节）全部插入到 4.docx 的
 *   3.1 总体框架设计【之后】；规则与规则 1 类似（同级连续插入，后续章节后延）。
 *   实现：11 条 SIBLING 规则，锚点均为 3.1，按源序逆序写入（6.11→6.1）保顺序。
 *
 * 固定输出：<项目根>/work/bigfile-merge-spec-2to4.docx
 * 同时统计合并总耗时、输出规模，供后续大文件优化评估。
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class BigFileMergeSpecTest {
    private static final Path OUTPUT_PATH = Paths.get(
        "work/bigfile-merge-spec-2to4-v4.docx");
    private static final Path DESKTOP_2 = Paths.get(TestFiles.DOC2);
    private static final Path DESKTOP_4 = Paths.get(TestFiles.DOC4);

    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    @Timeout(value = 30, unit = TimeUnit.MINUTES)
    @DisplayName("规格合并 2.docx -> 4.docx: 3 条规则(前插1.2 / 后插2.1 / 后插11节到3.1)")
    public void testSpecMerge(@TempDir Path tempDir) throws Exception {
        assertTrue(Files.isRegularFile(DESKTOP_2), "需要桌面 2.docx 源文件: " + DESKTOP_2);
        assertTrue(Files.isRegularFile(DESKTOP_4), "需要桌面 4.docx 目标文件: " + DESKTOP_4);

        Path targetCopy = tempDir.resolve("4_work.docx");
        Files.copy(DESKTOP_4, targetCopy, StandardCopyOption.REPLACE_EXISTING);
        Files.createDirectories(OUTPUT_PATH.getParent());

        MergePlan plan = new MergePlan();
        plan.setTargetFile(targetCopy);
        plan.setOutputFile(OUTPUT_PATH);

        // 规则 1：前插到 1.2 之前 → 锚点取上一个同级 1.1（SIBLING）
        plan.addRule(new MergeRule(DESKTOP_2, "3.1.1.2.1", "1.1", MergeRule.InsertMode.SIBLING));
        System.out.println("规则1(前插1.2前): 2.docx:3.1.1.2.1(海易办移动端升级) -> 4.docx:1.1(sibling)");
        // 预期：新章节变 1.2；原 1.2 参考资料 -> 1.3

        // 规则 2：后插到 2.1 末位 → 锚点取 2.1 本身（SIBLING 插到 2.1 整棵子树之后）
        plan.addRule(new MergeRule(DESKTOP_2, "3.1.1.2.4", "2.1", MergeRule.InsertMode.SIBLING));
        System.out.println("规则2(后插2.1后): 2.docx:3.1.1.2.4(统一通知) -> 4.docx:2.1(sibling)");
        // 预期：新章节变 2.2，位于 2.1.1 总体目标 之后

        // 规则 3：后插 11 节到 3.1 之后，按源序逆序(6.11→6.1)写入，保顺序
        int rangeCount = 0;
        for (int i = 11; i >= 1; i--) {
            plan.addRule(new MergeRule(DESKTOP_2,
                "3.2.1.2.1.6." + i, "3.1", MergeRule.InsertMode.SIBLING));
            rangeCount++;
        }
        System.out.println("规则3(后插11节到3.1后): 2.docx:3.2.1.2.1.6.1~6.11 -> 4.docx:3.1(sibling) x"
            + rangeCount + "（逆序写入保序）");
        // 预期：新章节变 3.2~3.12（6.1=3.2 ... 6.11=3.12）

        System.out.println("总规则数=" + plan.getRules().size()
            + " 源=" + DESKTOP_2.getFileName() + " 目标=" + targetCopy.getFileName()
            + " 输出=" + OUTPUT_PATH);

        Runtime rt = Runtime.getRuntime();
        System.gc();
        long heapBefore = rt.totalMemory() - rt.freeMemory();

        // ---- 执行合并并计时 ----
        long t0 = System.currentTimeMillis();
        MergeExecutor.execute(plan);
        long t1 = System.currentTimeMillis();
        double secs = (t1 - t0) / 1000.0;

        long heapAfter = rt.totalMemory() - rt.freeMemory();
        long maxHeap = rt.maxMemory();
        System.out.printf("合并完成: 耗时 %.2f s (%.1f min)%n", secs, secs / 60.0);
        System.out.printf("堆: 上限=%.1f GB, 合并前已用=%.1f GB, 合并后已用=%.1f GB%n",
            maxHeap / 1e9, heapBefore / 1e9, heapAfter / 1e9);

        // 校验输出存在且非空
        assertTrue(Files.isRegularFile(OUTPUT_PATH), "合并结果未生成: " + OUTPUT_PATH);
        long outSize = Files.size(OUTPUT_PATH);
        assertTrue(outSize > 0, "合并结果空: " + OUTPUT_PATH);
        System.out.printf("输出文件: %s (%.1f MB)%n", OUTPUT_PATH, outSize / 1e6);

        // ---- 顺序/结构断言：基于输出文档重建章节树 ----
        try (XWPFDocument out = new XWPFDocument(OPCPackage.open(OUTPUT_PATH.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(out);
            int topChapters = 0;
            for (SectionNode c : root.getChildren()) {
                if (c.getHeadingLevel() == 1) topChapters++;
            }
            System.out.println("顶层章节(Heading1)数=" + topChapters + "（目标原仅 3 章，不应膨胀）");

            // 规则1：新 1.2 = 海易办移动端升级；原 1.2 参考资料 后移为 1.3
            SectionNode n12 = root.findByNumber("1.2");
            SectionNode n13 = root.findByNumber("1.3");
            assertNotNull(n12, "未找到新 1.2 章节");
            assertTrue(n12.getHeadingText().contains("海易办移动端升级"),
                "新 1.2 应为『海易办移动端升级』，实际=" + n12.getHeadingText());
            assertEquals(5, n12.getChildren().size(),
                "海易办移动端升级 应带 5 个子章节（含正文），实际=" + n12.getChildren().size());
            assertNotNull(n13, "未找到后移的 1.3 章节");
            assertTrue(n13.getHeadingText().contains("参考资料"),
                "原 1.2 参考资料 应后移为 1.3，实际=" + n13.getHeadingText());
            System.out.println("  [规则1✓] 1.2=海易办移动端升级(子节" + n12.getChildren().size()
                + "), 1.3=参考资料(已后移)");
            // 位置正确性：新 1.2 文档位置应早于被后移的 1.3（即“插到 1.2 之前”）
            int idx12 = docOrderIndex(root, n12);
            int idx13 = docOrderIndex(root, n13);
            assertTrue(idx12 >= 0 && idx13 >= 0 && idx12 < idx13,
                "新 1.2(海易办) 文档位置应早于后移的 1.3(参考资料)：idx12=" + idx12 + " idx13=" + idx13);

            // 规则2：新 2.2 = 统一通知，且位于 2.1.1 总体目标 之后（文档顺序）
            SectionNode n21 = root.findByNumber("2.1");
            SectionNode n211 = root.findByNumber("2.1.1");
            SectionNode n22 = root.findByNumber("2.2");
            assertNotNull(n21, "未找到 2.1 项目建设目标");
            assertNotNull(n211, "未找到 2.1.1 总体目标");
            assertNotNull(n22, "未找到新 2.2 章节（统一通知）");
            assertTrue(n22.getHeadingText().contains("统一通知"),
                "新 2.2 应为『统一通知』，实际=" + n22.getHeadingText());
            assertEquals(6, n22.getChildren().size(),
                "统一通知 应带 6 个子章节，实际=" + n22.getChildren().size());
            // 文档顺序：统一通知 必须在 2.1.1 总体目标 之后（用标题段落在文档中的真实下标比较）
            int idx211 = docOrderIndex(root, n211);
            int idx22 = docOrderIndex(root, n22);
            assertTrue(idx22 > idx211,
                "统一通知(2.2) 文档位置应晚于 2.1.1 总体目标：idx22=" + idx22 + " idx211=" + idx211);
            System.out.println("  [规则2✓] 2.2=统一通知(子节" + n22.getChildren().size()
                + ")，文档位置在 2.1.1 总体目标 之后(idx22=" + idx22 + " > idx211=" + idx211 + ")");

            // 规则3：3.2~3.12 = 11 节，3.2=企业上市合法合规信息核查(6.1)，3.12=企业人员住房公积金缴存信息核查(6.11)
            SectionNode n32 = root.findByNumber("3.2");
            SectionNode n312 = root.findByNumber("3.12");
            assertNotNull(n32, "未找到新 3.2 章节");
            assertTrue(n32.getHeadingText().contains("企业上市合法合规信息核查"),
                "新 3.2 应为『企业上市合法合规信息核查』(源6.1)，实际=" + n32.getHeadingText());
            assertNotNull(n312, "未找到新 3.12 章节");
            assertTrue(n312.getHeadingText().contains("企业人员住房公积金缴存信息核查"),
                "新 3.12 应为『企业人员住房公积金缴存信息核查』(源6.11)，实际=" + n312.getHeadingText());
            // 计数 3.2~3.12 共 11 节
            int cnt = 0;
            for (int i = 2; i <= 12; i++) {
                if (root.findByNumber("3." + i) != null) cnt++;
            }
            assertEquals(11, cnt, "3.2~3.12 应为 11 节，实际=" + cnt);
            // 顺序正确性：3.2 文档位置必须在 3.1 之后
            SectionNode n31 = root.findByNumber("3.1");
            assertNotNull(n31, "未找到 3.1 总体框架设计");
            assertTrue(docOrderIndex(root, n32) > docOrderIndex(root, n31),
                "3.2 文档位置应晚于 3.1 总体框架设计");
            System.out.println("  [规则3✓] 3.2=企业上市合法合规信息核查 ... 3.12=企业人员住房公积金缴存信息核查"
                + "，共 " + cnt + " 节，均在 3.1 之后且顺序正确");

            // 顶层章节不应膨胀（目标原 3 章，合并只是把内容塞进已有章节树，不应新增顶层章）
            assertTrue(topChapters <= 6,
                "顶层章节膨胀: topChapters=" + topChapters + "（预期仅目标原有章节）");

            // ---- 双重编号回归断言（核心！用户反馈的根因）----
            // 目标文档 4.docx 的标题样式链 heading2/3/4 均 basedOn heading1(id=3, numId=1)，
            // 故所有标题会继承"样式自动编号"。原始标题文本无编号，靠自动编号显示（正确）；
            // 合并插入的标题文本被写入编号，若段落级不显式关闭，则文本编号 + 自动编号叠加成
            // 双重编号（Word 渲染为 "1.2. 1.2海易办移动端升级"）。
            // 因此断言：凡"文本以层级编号开头"的真实标题，其段落级 numPr/numId 必须为 0（关闭继承）；
            // 凡"文本不以编号开头"的真实标题（如参考资料），不得被写成 numId=0（须保留自动编号）。
            int doubleRisk = 0, keptAutoNumber = 0, wronglyZeroed = 0;
            for (XWPFParagraph p : out.getParagraphs()) {
                if (!com.docxmerger.parser.HeadingDetector.isRealHeading(p)) continue;
                String t = p.getText() == null ? "" : p.getText().trim();
                boolean textStartsWithNumber =
                    t.matches("^\\d+(?:\\.\\d+)*\\.?\\s*.*$");
                org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = p.getCTP();
                boolean hasParaNumId0 = false;
                if (ctp.isSetPPr() && ctp.getPPr().isSetNumPr()
                        && ctp.getPPr().getNumPr().isSetNumId()) {
                    String v = ctp.getPPr().getNumPr().getNumId().getVal().toString();
                    hasParaNumId0 = "0".equals(v);
                }
                if (textStartsWithNumber) {
                    if (!hasParaNumId0) {
                        doubleRisk++;
                        System.out.println("  [双重编号风险] 文本含编号但无 numId=0: " + t);
                    }
                } else {
                    // 文本无编号：必须保留样式自动编号（不应被误写成 numId=0）
                    if (hasParaNumId0) {
                        wronglyZeroed++;
                        System.out.println("  [误伤自动编号] 文本无编号却被 numId=0: " + t);
                    } else {
                        keptAutoNumber++;
                    }
                }
            }
            assertEquals(0, doubleRisk,
                "存在 '文本含编号但未关闭样式自动编号' 的双重编号风险段落，数量=" + doubleRisk);
            assertEquals(0, wronglyZeroed,
                "存在 '文本无编号却被误写成 numId=0' 而丢失自动编号的段落，数量=" + wronglyZeroed);
            System.out.println("  [双重编号回归✓] doubleRisk=0, wronglyZeroed=0, 保留自动编号="
                + keptAutoNumber + "（如参考资料/术语和定义）");

            System.out.println("全部断言通过 ✅　合并耗时 " + secs + " s");
        }
        System.out.println("建议用 Word 打开核对: " + OUTPUT_PATH);
    }

    /**
     * 返回某章节在章节树前序遍历中的序号（文档顺序）。
     * 用树自身的遍历顺序判断“谁在前/在后”，不依赖段落对象身份
     * （POI 对插入后重开文档的 getParagraphs() 与建树时的段落实例可能不一致）。
     */
    private static int docOrderIndex(SectionNode root, SectionNode target) {
        int[] state = {0, -1}; // state[0]=计数器, state[1]=命中序号
        docOrderWalk(root, target, state);
        return state[1];
    }

    private static void docOrderWalk(SectionNode n, SectionNode target, int[] state) {
        if (state[1] != -1) return;
        if (n == target) { state[1] = state[0]; return; }
        state[0]++;
        for (SectionNode c : n.getChildren()) docOrderWalk(c, target, state);
    }
}
