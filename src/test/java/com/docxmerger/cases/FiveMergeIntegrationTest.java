package com.docxmerger.cases;

import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFStyle;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;

import java.io.FileInputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

import static org.junit.jupiter.api.Assertions.*;

public class FiveMergeIntegrationTest {

    // 依赖本机真实大文件（桌面 4.docx / 5.docx）的集成验证：文件不存在时自动跳过。
    // 本机跑：mvn -o test -Dtest.four=C:/.../4.docx -Dtest.five=C:/.../5.docx
    private static final String FOUR = System.getProperty("test.four", "");
    private static final String FIVE = System.getProperty("test.five", "");
    private static final Path OUT = Path.of(System.getProperty("test.out", "target/merged_4_5_v9.docx"));

    @Test
    void mergeThreeRules() throws Exception {
        org.junit.jupiter.api.Assumptions.assumeTrue(!FOUR.isEmpty() && Files.exists(Path.of(FOUR)),
                "跳过：需要本机文件 4.docx（-Dtest.four=<路径>），仅本机集成验证用");
        org.junit.jupiter.api.Assumptions.assumeTrue(!FIVE.isEmpty() && Files.exists(Path.of(FIVE)),
                "跳过：需要本机文件 5.docx（-Dtest.five=<路径>）");
        MergePlan plan = new MergePlan(Path.of(FOUR), OUT);

        // 规则1：海易办移动端升级(及子章节) 插到 1.1 编写目的 之后(=1.2 参考资料 之前)
        plan.addRule(new MergeRule(Path.of(FIVE), "3.1.1.2.1", "1.1",
                MergeRule.InsertMode.SIBLING));

        // 规则2：统一通知(及子章节) 插到 2.1 项目建设目标 之后(整棵子树之后，含 2.1.1)
        plan.addRule(new MergeRule(Path.of(FIVE), "3.1.1.2.4", "2.1",
                MergeRule.InsertMode.SIBLING));

        // 规则3：企业上市合法合规信息核查(6.1) ~ 企业人员住房公积金缴存信息核查(6.11)
        //        插到 3.1 总体框架设计 之后(同级)。
        // 注：以逆序加入(11→1)，等价于 MergeRule.parseList 的区间逆序语义——
        // 多个章节插入同一锚点(3.1)时，后插入的会叠在前一次之前，逆序写入可还原正序。
        // (此处直接构造，避免 parseList 在 Windows 盘符路径 "C:/..." 上按首个 ':' 误切的缺陷)
        for (int i = 11; i >= 1; i--) {
            plan.addRule(new MergeRule(Path.of(FIVE),
                    "3.2.1.2.1.6." + i, "3.1", MergeRule.InsertMode.SIBLING));
        }

        System.out.println("计划规则数(含区间展开): " + plan.getRules().size());
        MergeExecutor.execute(plan);

        // ---- 读取合并结果并校验 ----
        SectionNode root;
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(OUT.toFile()))) {
            root = SectionTreeBuilder.build(doc);
        }
        StringBuilder sb = new StringBuilder("========== 合并后章节树 ==========\n");
        dump(root, "", sb);
        Files.writeString(Path.of("target/merged_4_5_tree_v9.txt"),
                sb.toString(), StandardCharsets.UTF_8);
        System.out.println(sb);

        // 规则1 校验：海易办移动端升级 应变成 1.2
        SectionNode hai = findByTitleContains(root, "海易办移动端升级");
        assertNotNull(hai, "合并后应包含『海易办移动端升级』");
        assertEquals("1.2", hai.getSectionNumber(),
                "海易办移动端升级 应为 1.2 (插在 1.1 之后、1.2 参考资料之前)");
        assertTrue(hai.getChildren().size() >= 1, "应带子章节(首页功能集合等)");
        // 参考资料 应后移为 1.3
        SectionNode ref = findByTitleContains(root, "参考资料");
        assertNotNull(ref, "应包含『参考资料』");
        assertEquals("1.3", ref.getSectionNumber(), "参考资料 应后移为 1.3");
        // 术语和定义 应后移为 1.4
        SectionNode term = findByTitleContains(root, "术语和定义");
        assertNotNull(term, "应包含『术语和定义』");
        assertEquals("1.4", term.getSectionNumber(), "术语和定义 应后移为 1.4");

        // 规则2 校验：统一通知 应位于 2.1.1 总体目标 之后(成为 2.2 同级)
        SectionNode tong = findByTitleContains(root, "统一通知");
        assertNotNull(tong, "合并后应包含『统一通知』");
        assertEquals("2.2", tong.getSectionNumber(),
                "统一通知 应位于 2.1 子树之后、成为 2.2");
        assertTrue(tong.getChildren().size() >= 1, "应带子章节(消息通知渠道管理等)");

        // 规则3 校验：11 个核查章节应位于 3.1 之后，依次 3.2..3.12
        String[] expect = {
                "企业上市合法合规信息核查", "企业城市管理领域无违法违规信息核查",
                "企业规划自然资源领域无违法违规信息核查", "企业违反劳动保障法律法规信息核查",
                "企业生态环境保护领域无违法违规信息核查", "企业市场监管领域无违法违规信息核查",
                "企业卫生和人员健康领域无违法违规信息核查", "企业文化和旅游市场领域无违法违规信息核查",
                "企业应急管理领域无违法违规信息核查", "企业住房、工程建设领域无违法违规信息核查",
                "企业人员住房公积金缴存信息核查"
        };
        SectionNode g1 = findByTitleContains(root, "企业上市合法合规信息核查");
        assertNotNull(g1, "应包含『企业上市合法合规信息核查』(6.1)");
        assertEquals("3.2", g1.getSectionNumber(), "6.1 应为 3.2");
        SectionNode g11 = findByTitleContains(root, "企业人员住房公积金缴存信息核查");
        assertNotNull(g11, "应包含『企业人员住房公积金缴存信息核查』(6.11)");
        assertEquals("3.12", g11.getSectionNumber(), "6.11 应为 3.12");
        // 各系统关系设计 应后移为 3.13
        SectionNode rel = findByTitleContains(root, "各系统关系设计");
        assertNotNull(rel, "应包含『各系统关系设计』");
        assertEquals("3.13", rel.getSectionNumber(), "各系统关系设计 应后移为 3.13");

        // 正文内容确已插入：3.2(企业上市合法合规信息核查) 下应有正文内容（输入要素描述等标签），
        // 但这些标签不应成为独立的章节标题节点（它们是 Normal 样式的正文段落）。
        // 注意：这些标签在源文档中是文本编号模式检测到的伪标题，经 normalizeHeadingLevels
        // 强制归一化为 Normal 后，不再是树中的子节点，而是父节点的 directBodyElements。
        // 因此 g1 可能有也可能没有子 SectionNode（取决于其下是否还有结构性子标题），
        // 但一定应有正文元素。
        SectionNode g1child = g1.getChildren().isEmpty() ? null : g1.getChildren().get(0);
        // 输入要素描述 不应是独立章节标题（不应在树中找到以它为 title 的节点）
        SectionNode inputDescNode = findByTitleContains(g1, "输入要素描述");
        if (inputDescNode == null) inputDescNode = findByTitleContains(root, "输入要素描述");
        assertNull(inputDescNode,
                "『输入要素描述』应为正文段落(非章节标题)，不应出现在章节树中作为独立节点");
        // 父节点应有正文元素（包含输入要素描述等内容）
        assertTrue(!g1.getDirectBodyElements().isEmpty(),
                "核查章节下应有正文内容(输入/功能/输出要素描述作为正文段落)");

        // 样式校验：正文内小标题应套用目标 HeadingN 样式，且 outlineLvl=9（不出现在目录）
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(OUT.toFile()))) {
            int checked = 0;
            for (XWPFParagraph p : doc.getParagraphs()) {
                String text = p.getText().trim();
                if (isBodyHeadingLike(text)) {
                    String style = p.getStyle();
                    assertNotNull(style, "正文小标题 '" + text + "' 应套用目标标题样式");
                    assertTrue(!style.isEmpty() && !"Normal".equalsIgnoreCase(style),
                            "正文小标题 '" + text + "' 应套用目标标题样式(非正文 Normal)，实际=" + style);
                    // 目标文档可能用自定义样式 ID（如 "9"/"6"）作为标题样式而非标准 HeadingN，
                    // 故只校验该样式在文档样式表中已定义，且非 Normal。
                    assertNotNull(doc.getStyles().getStyle(style),
                            "正文小标题 '" + text + "' 的目标样式 '" + style + "' 必须在文档样式表中已定义");
                    CTP ctp = p.getCTP();
                    assertTrue(ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl(),
                            "正文小标题 '" + text + "' 应显式设置 outlineLvl");
                    long ol = ctp.getPPr().getOutlineLvl().getVal().longValue();
                    assertEquals(9L, ol,
                            "正文小标题 '" + text + "' outlineLvl 应为 9（正文文本，不出现在目录）");
                    checked++;
                }
            }
            assertTrue(checked >= 3, "应至少检查 3 个正文小标题的样式");

            // 用户明确诉求：合并后的真实章节标题应使用目标文档的“标准标题 N”样式
            // （HeadingN / 标题N），而不是目录样式（toc N / 目录N）。
            // 4.docx 中 2.1 项目建设目标 实际套用的是目录样式 "toc 2"(id=14)，
            // 因此合并后的 2.2 统一通知 不应继承 toc 2，而应改用标准标题2样式。
            String heading2Id = findStandardHeadingStyleId(doc, 2);
            String heading3Id = findStandardHeadingStyleId(doc, 3);
            assertNotNull(heading2Id, "目标文档中应存在标准标题2样式(Heading2/标题2)");
            assertNotNull(heading3Id, "目标文档中应存在标准标题3样式(Heading3/标题3)");

            String s22 = findStyleByText(doc, "统一通知");
            String s221 = findStyleByText(doc, "消息通知渠道管理");
            assertNotNull(s22, "应能在合并结果中找到 2.2 统一通知 的样式");
            assertNotNull(s221, "应能在合并结果中找到 2.2.1 消息通知渠道管理 的样式");
            assertEquals(heading2Id, s22,
                    "2.2 统一通知 应使用目标文档标准标题2样式(实际: " + s22 + ")");
            assertEquals(heading3Id, s221,
                    "2.2.1 消息通知渠道管理 应使用目标文档标准标题3样式(实际: " + s221 + ")");

            // 旁证：2.1 项目建设目标 仍是目录样式（未被改写），与 2.2 不同
            String s21 = findStyleByText(doc, "项目建设目标");
            if (s21 != null) {
                assertNotEquals(s21, s22,
                        "2.2 统一通知 不应与 2.1 项目建设目标 共用目录样式(实际均为: " + s21 + ")");
            }

            // ---- 双重编号回归断言（核心！）----
            // 标题样式链 heading2/3/4 均 basedOn heading1(id=3, numId=1)，所有标题继承自动编号。
            // 文本含编号的插入标题必须段落级 numId=0 关闭继承；文本无编号的标题（参考资料等）
            // 必须保留自动编号（不得被误写成 numId=0）。
            int doubleRisk = 0, wronglyZeroed = 0, keptAutoNumber = 0;
            for (XWPFParagraph p : doc.getParagraphs()) {
                if (!com.docxmerger.parser.HeadingDetector.isRealHeading(p)) continue;
                String t = p.getText() == null ? "" : p.getText().trim();
                boolean textStartsWithNumber = t.matches("^\\d+(?:\\.\\d+)*\\.?\\s*.*$");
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
                + keptAutoNumber);
        }
    }

    private static String findStyleByText(XWPFDocument doc, String substr) {
        for (XWPFParagraph p : doc.getParagraphs()) {
            if (p.getText().contains(substr)) {
                return p.getStyle();
            }
        }
        return null;
    }

    /**
     * 在文档中查找指定层级的“标准标题样式”ID：
     * 先尝试常见 styleId（HeadingN / 标题N / 数字ID），再按样式名称匹配。
     */
    private static String findStandardHeadingStyleId(XWPFDocument doc, int level) {
        XWPFStyles styles = doc.getStyles();
        if (styles == null) return null;
        // 常见 styleId 候选（仅标准命名；不含纯数字 id——中文/WPS 模板里纯数字 id
        // 常对应 Title/正文等非标题样式，例如 4.docx 中 id=2 是 Title、id=4 才是 heading 2）。
        for (String cand : new String[]{"Heading" + level, "标题" + level}) {
            XWPFStyle st = styles.getStyle(cand);
            if (st != null) return cand;
        }
        // 按名称匹配标准标题
        Set<String> seen = new HashSet<>();
        for (XWPFParagraph p : doc.getParagraphs()) {
            String sid = p.getStyle();
            if (sid == null || !seen.add(sid)) continue;
            XWPFStyle st = styles.getStyle(sid);
            if (st != null) {
                String name = st.getName();
                if (name != null) {
                    String lower = name.toLowerCase().trim();
                    if (lower.equals("heading " + level) || lower.equals("heading" + level)
                            || lower.equals("标题 " + level) || lower.equals("标题" + level)) {
                        return sid;
                    }
                }
            }
        }
        return null;
    }

    private static boolean isBodyHeadingLike(String text) {
        if (text == null) return false;
        String[] keywords = {"输入要素描述", "输入画面设计", "输入字段定义", "功能描述", "输出要素描述"};
        for (String kw : keywords) {
            if (text.contains(kw)) return true;
        }
        return false;
    }

    private static SectionNode findByTitleContains(SectionNode root, String sub) {
        for (SectionNode c : root.getChildren()) {
            String t = c.getTitle() == null ? "" : c.getTitle();
            if (t.contains(sub)) return c;
            SectionNode r = findByTitleContains(c, sub);
            if (r != null) return r;
        }
        return null;
    }

    private static void dump(SectionNode node, String indent, StringBuilder sb) {
        for (SectionNode c : node.getChildren()) {
            String num = c.getSectionNumber() == null ? "?" : c.getSectionNumber();
            int lvl = c.getHeadingLevel();
            String txt = c.getTitle() == null ? "" : c.getTitle();
            int elems = 0;
            try { elems = c.getAllElements().size(); } catch (Exception ignored) {}
            sb.append(String.format("%-14s L%d  [%d elems]  %s%n",
                    indent + num, lvl, elems, txt));
            dump(c, indent + "  ", sb);
        }
    }
}
