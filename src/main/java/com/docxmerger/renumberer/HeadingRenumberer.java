package com.docxmerger.renumberer;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.util.SectionNumberUtils;
import com.docxmerger.util.HeadingNumberingFixer;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFStyle;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTNumPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.math.BigInteger;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 标题重编号器 - 合并后重新计算所有章节的编号
 *
 * 支持两种编号模式：
 * A) 文字编号：标题文本本身包含编号，如 "1.1 引言"
 * B) 列表编号：通过 numPr 自动编号，标题文本不含数字
 */
public class HeadingRenumberer {
    private static final Logger LOG = LoggerFactory.getLogger(HeadingRenumberer.class);

    /**
     * 匹配标题文本开头的编号：如 "1.2.3 "、"1 "、"2.2.1 .1 "（编号段间允许空格）。
     * 某些从 WPS / 在线编辑器复制的文档会在编号内部留空格，必须兼容。
     */
    private static final Pattern HEADING_NUMBER_PATTERN = Pattern.compile("^(\\d+(?:\\s*\\.\\s*\\d+)*)\\s*");

    /**
     * 对文档进行标题重编号
     * 合并后章节顺序可能已变化，需要根据章节树的实际结构重新计算编号
     */
    public static void renumber(XWPFDocument doc) {
        SectionNode root = SectionTreeBuilder.build(doc);
        renumberNode(root, "");
        // 修复“双重编号”：若文档标题文本含编号而 heading 样式又带自动编号 numPr，
        // 关闭从样式继承来的列表编号，编号只由文本提供（导航大纲不受影响）。
        HeadingNumberingFixer.fix(doc);
    }

    /**
     * 局部重编号（保原号）：仅对合并新插入进来的子树按新父级重新编号（reroot），
     * 目标文档原有章节编号一律保留；被插入子树后续的原兄弟章节若发生位移则顺次后移
     * （位移效果与旧全局重编号一致，故 SIBLING 模式行为不变）。
     *
     * <p>与 {@link #renumber(XWPFDocument)} 的区别：旧实现从根对整个文档做位置化重编号，
     * 会把目标文档（如 2.docx）原本正确的编号（3.x）整体覆盖为 1.x。本方法通过
     * insertedHeadings（ElementCopier 记录的插入标题 CTP）识别“新插入子树”，只 reroot 它们；
     * 原章节保持原编号，只有真正发生位移的原兄弟才被改写——从而实现“保原号 + 末位追加”。</p>
     *
     * @param doc              合并后的目标文档
     * @param insertedHeadings 本次合并新插入的标题段落 CTP 列表（可为空；为空时退化为仅对
     *                         发生位移的原章节做位置化编号，属保守的局部重编号）
     */
    public static void renumberLocal(XWPFDocument doc, List<CTP> insertedHeadings) {
        SectionNode root = SectionTreeBuilder.build(doc);
        Set<CTP> insertedSet = new HashSet<>(insertedHeadings);
        renumberChildren(root, "", insertedSet);
        // 修复“双重编号”：关闭从样式继承来的列表编号，编号只由文本提供（导航大纲不受影响）。
        HeadingNumberingFixer.fix(doc);
    }

    /**
     * 递归处理某父节点下的直接子章节，实现“保原号 + 末位追加 / 同级位移”：
     *  - 新插入的子章节（insertedSet 命中）：整体 reroot 到其位置化编号 posNumber
     *    （CHILD：成为末位子章节；SIBLING：成为顺位兄弟）。rerootSubtree 递归重排整棵子树。
     *  - 原章节：默认“保原号”——保持原有文本编号，绝不改写（CHILD 模式下目标原有章节
     *    均属此类，修复此前 isForeignNumber 把“编号不在位置序号上”的原章节误判为外来、
     *    导致 2.docx 整篇从根重编号为 1.x 的问题）。
     *    仅当本层【前面已出现过插入兄弟】（SIBLING 模式位移）时，后续原兄弟才顺次后移
     *    到 posNumber（位移效果与原全局重编号一致，故 SIBLING 行为不变）。
     */
    private static void renumberChildren(SectionNode parent, String parentNumber, Set<CTP> insertedSet) {
        renumberChildren(parent, parentNumber, insertedSet, false);
    }

    private static void renumberChildren(SectionNode parent, String parentNumber,
                                         Set<CTP> insertedSet, boolean parentShifted) {
        List<SectionNode> children = parent.getChildren();
        // 本层是否已有“前置插入兄弟”：仅 SIBLING 模式下会在某原兄弟之前插入章节，
        // 从而需要让其后继原兄弟顺次后移；CHILD 模式下插入子树在目标“内部”（更深一层），
        // 本层不会出现前置插入兄弟，故所有原兄弟一律保原号。
        boolean insertedBefore = false;
        for (int i = 0; i < children.size(); i++) {
            SectionNode child = children.get(i);
            String posNumber = parentNumber.isEmpty()
                    ? String.valueOf(i + 1)
                    : parentNumber + "." + (i + 1);
            XWPFParagraph para = child.getHeadingParagraph();
            if (para == null) {
                // 无标题节点（异常情形）：仍递归处理其子级，避免遗漏
                renumberChildren(child, posNumber, insertedSet, parentShifted);
                continue;
            }
            CTP ctp = para.getCTP();
            String textNumber = extractNumberFromHeading(para.getText());
            if (insertedSet.contains(ctp)) {
                // 插入子树：整体 reroot 到 posNumber，递归由 rerootSubtree 内部完成。
                rerootSubtree(child, posNumber, textNumber);
                insertedBefore = true;
            } else {
                // 原章节
                if (insertedBefore || parentShifted) {
                    // 本层前面已有插入兄弟（SIBLING 位移），或父节点已位移：
                    // 当前节点必须按位置化编号重建，并继续向下传递位移标记，
                    // 保证整棵子树同步后移。
                    String oldNumber = textNumber != null ? textNumber : child.getSectionNumber();
                    if (!posNumber.equals(oldNumber)) {
                        renumberHeading(para, oldNumber, posNumber);
                    }
                    renumberChildren(child, posNumber, insertedSet, true);
                } else {
                    // 保原号：原编号保持不变；递归时父编号用原编号，确保子孙编号一致。
                    String keepNumber = textNumber != null ? textNumber : child.getSectionNumber();
                    renumberChildren(child, keepNumber, insertedSet, false);
                }
            }
        }
    }

    /**
     * reroot 整棵插入子树：把根节点文本编号改写为 targetNumber，并按“源自身编号”逐层把子孙的
     * 相对编号（相对其父源编号的前缀）一并平移。例如源子树 3.10 / 3.10.1 / 3.10.2，reroot 到 3.1.1.1.5：
     *   3.10    -> 3.1.1.1.5      （源自身=3.10，相对父源前缀""）
     *   3.10.1  -> 3.1.1.1.5.1    （源自身=3.10.1，相对父源3.10前缀".1"）
     *   3.10.2  -> 3.1.1.1.5.2
     * 实现要点：每个节点的目标编号 = 父节点目标编号 + 其“源编号相对父源编号”的后缀，因此只按源树
     * 相对结构平移，不会重复叠加层级（旧的“相对根源”写法会在深子树处多叠一级）。
     * 若 sourceNumber 为 null（源标题无文本编号、纯自动编号），则退化为位置化重建。
     */
    private static void rerootSubtree(SectionNode node, String targetNumber, String sourceNumber) {
        applyRerootNumber(node, targetNumber, sourceNumber);
        List<SectionNode> children = node.getChildren();
        for (int i = 0; i < children.size(); i++) {
            SectionNode child = children.get(i);
            String childText = extractNumberFromHeading(child.getHeadingText());
            String childSrc = childText != null ? childText : child.getSectionNumber();
            String childTarget;
            if (sourceNumber != null && childSrc != null && childSrc.startsWith(sourceNumber)) {
                childTarget = targetNumber + childSrc.substring(sourceNumber.length());
            } else {
                // 异常：源子孙编号不以父源编号开头，退化为位置化
                childTarget = targetNumber + "." + (i + 1);
            }
            rerootSubtree(child, childTarget, childSrc);
        }
    }

    /** 对单个节点落地其 reroot 后的目标编号（文本编号替换 / 注入）。 */
    private static void applyRerootNumber(SectionNode node, String targetNumber, String sourceNumber) {
        XWPFParagraph para = node.getHeadingParagraph();
        if (para == null) return;
        String textNumber = extractNumberFromHeading(para.getText());
        String srcNum = textNumber != null ? textNumber : node.getSectionNumber();
        if (sourceNumber != null) {
            if (srcNum != null && srcNum.startsWith(sourceNumber)) {
                String relative = srcNum.substring(sourceNumber.length());
                setHeadingNumber(para, srcNum, targetNumber + relative);
            } else {
                // 异常退化：源编号与父源不一致，直接按给定 targetNumber 落地
                if (textNumber != null) {
                    setHeadingNumber(para, textNumber, targetNumber);
                } else {
                    injectHeadingNumber(para, targetNumber);
                }
            }
        } else {
            if (textNumber != null) {
                setHeadingNumber(para, textNumber, targetNumber);
            } else {
                injectHeadingNumber(para, targetNumber);
            }
        }
    }

    /** 改写/注入标题编号：oldNumber 非空走 renumberHeading（替换），空则注入位置化编号。 */
    private static void setHeadingNumber(XWPFParagraph para, String oldNumber, String newNumber) {
        if (oldNumber != null && !oldNumber.isEmpty()) {
            renumberHeading(para, oldNumber, newNumber);
        } else {
            injectHeadingNumber(para, newNumber);
        }
    }

    /**
     * 递归重编号
     */
    private static void renumberNode(SectionNode node, String parentNumber) {
        List<SectionNode> children = node.getChildren();
        for (int i = 0; i < children.size(); i++) {
            SectionNode child = children.get(i);
            String correctNumber;
            if (parentNumber.isEmpty()) {
                correctNumber = String.valueOf(i + 1);
            } else {
                correctNumber = parentNumber + "." + (i + 1);
            }

            // 重编号当前节点的标题
            XWPFParagraph headingParagraph = child.getHeadingParagraph();
            if (headingParagraph != null) {
                // 从标题文本中提取旧编号（null 表示文本无编号）；oldNumber 回退到段落位置编号
                String textNumber = extractNumberFromHeading(headingParagraph.getText());
                String oldNumber = textNumber != null ? textNumber : child.getSectionNumber();
                boolean autoNumbered = hasEffectiveAutoNumbering(headingParagraph);
                if (!correctNumber.equals(oldNumber)) {
                    // 原有逻辑：文本编号与位置不符 → 替换（无论是否自动编号，保持原行为，
                    // 例如 5.docx→4.docx 合并中自动编号标题的“旧文本编号”需改写为正确位置编号）。
                    renumberHeading(headingParagraph, oldNumber, correctNumber);
                } else if (textNumber == null && !autoNumbered) {
                    // 新增修复：文本无编号且样式无自动编号（如反向合并的 3.docx 标题、
                    // 2.docx 仅靠文本编号）→ 按章节树位置注入文本编号，修复“序号全部丢失”。
                    // 自动编号标题（autoNumbered）交由 Word 渲染序号，不在此改写文本。
                    injectHeadingNumber(headingParagraph, correctNumber);
                    LOG.info("标题注入文本编号: {} ({})", correctNumber,
                        headingParagraph.getText() == null ? "" : headingParagraph.getText().trim());
                }
            }

            // 更新节点的编号
            child.setSectionNumber(correctNumber);

            // 递归处理子节点
            renumberNode(child, correctNumber);
        }
    }

    /**
     * 重编号标题段落
     *
     * 模式A（文字编号）：标题文本以数字开头，如 "1.1 概述"
     * 模式B（列表编号）：标题文本不含数字，由 Word 自动编号
     *
     * 对于从其他文档插入的章节，标题文本中的编号可能与当前编号不匹配，
     * 此时仍然尝试替换标题文本开头的数字编号。
     */
    private static void renumberHeading(XWPFParagraph paragraph, String oldNumber, String newNumber) {
        String fullText = paragraph.getText();

        // 检查是否为文字编号模式
        Matcher matcher = HEADING_NUMBER_PATTERN.matcher(fullText);
        if (matcher.find()) {
            // rawTextNumber 保留源编号中的空格（如 "2.2.1 .1"），用于精确定位替换；
            // textNumber 去空格后用于与 oldNumber 比较。
            String rawTextNumber = matcher.group(1).trim();
            String textNumber = rawTextNumber.replaceAll("\\s+", "");

            // 只有当文本中的编号与旧编号匹配时才替换
            if (textNumber.equals(oldNumber) || textNumber.startsWith(oldNumber)) {
                // 文字编号模式：替换文本中的编号
                replaceHeadingNumber(paragraph, rawTextNumber, newNumber);
                return;
            }

            // 对于从其他文档插入的章节：标题文本包含数字编号但编号不匹配
            // 仍然替换为新的编号（这表示该章节是从其他文档插入的）
            if (isValidSectionNumber(textNumber) && !textNumber.equals(newNumber)) {
                replaceHeadingNumber(paragraph, rawTextNumber, newNumber);
                return;
            }
        }

        // 如果标题文本包含旧编号（可能格式略有不同），尝试替换
        if (fullText != null && normalizeSpaces(fullText).contains(oldNumber)) {
            replaceHeadingNumber(paragraph, oldNumber, newNumber);
            return;
        }

        // 兜底：标题文本仍无编号（源文档标题本身不含文本编号，如反向合并的 3.docx），
        // 且样式无自动编号（Word 不会自行渲染出序号）→ 按章节树位置注入文本编号，
        // 修复“序号全部丢失”。注入后由 HeadingNumberingFixer 据文本编号关闭自动编号，
        // 保证渲染出正确序号；自动编号样式（autoNumbered）则保持文本不变、交由 Word 渲染。
        if (extractNumberFromHeading(fullText) == null && !hasEffectiveAutoNumbering(paragraph)) {
            injectHeadingNumber(paragraph, newNumber);
            LOG.info("标题注入文本编号: {} ({})", newNumber, fullText == null ? "" : fullText.trim());
        } else {
            // 列表编号模式或无法识别的模式：不修改文本
            // Word 会在打开文档时根据 numPr 自动计算编号
            LOG.debug("标题文本不包含旧编号 {}，可能是列表编号模式: {}", oldNumber, fullText);
        }
    }

    /**
     * 向“文本无编号”的标题段落注入位置化文本编号。
     *
     * <p>用于修复反向合并等场景下“序号丢失”：源文档标题本身不含文本编号（如 3.docx 的
     * heading 2/3 仅依赖样式自动编号，文本为纯标题），目标文档标题样式又无 numId 自动编号
     * （如 2.docx 仅靠文本编号），合并后标题既无文本编号又无自动编号 → 序号彻底丢失。
     * 此处按章节树位置补写“编号. 标题”文本，后续 HeadingNumberingFixer 据文本编号关闭
     * 自动编号，渲染出正确序号。</p>
     *
     * <p>保留首个 run 的字符/段落格式，承载“编号. 标题”整体文本；清空其余 run，避免残留
     * 旧标题文本造成重复（与 DocxNormalizer.updateHeadingText 思路一致）。</p>
     */
    private static void injectHeadingNumber(XWPFParagraph paragraph, String number) {
        String fullText = paragraph.getText();
        if (fullText == null) fullText = "";
        fullText = fullText.trim();
        String newText = number + ". " + fullText;
        List<XWPFRun> runs = paragraph.getRuns();
        if (runs.isEmpty()) {
            XWPFRun r = paragraph.createRun();
            r.setText(newText);
            return;
        }
        runs.get(0).setText(newText, 0);
        for (int i = 1; i < runs.size(); i++) {
            XWPFRun run = runs.get(i);
            if (run.getText(0) != null) {
                run.setText("", 0);
            }
        }
    }

    /**
     * 判断段落是否“样式级/段落级带有效自动编号”（numPr/numId != 0，含 basedOn 继承链）。
     * 用于区分两类“文本无编号”的标题：
     *  - 自动编号标题：Word 打开时由 numId 引用列表定义渲染出序号，不应改写为文本编号；
     *  - 非自动编号标题（如 2.docx 仅靠文本编号、或合并后样式无 numId）：文本无编号即真正丢失，
     *    需由 {@link #injectHeadingNumber} 补写文本编号。
     * 若无法确定（样式表缺失/异常），保守返回 false（允许注入，避免序号丢失）。
     */
    private static boolean hasEffectiveAutoNumbering(XWPFParagraph p) {
        try {
            String sid = p.getStyle();
            if (sid == null || sid.isEmpty()) {
                // 段落级直接带 numPr 也算（覆盖样式）
                return paragraphNumIdNonZero(p.getCTP());
            }
            XWPFDocument doc = p.getDocument();
            if (doc == null) return false;
            XWPFStyles styles = doc.getStyles();
            if (styles == null) return paragraphNumIdNonZero(p.getCTP());
            Set<String> visited = new HashSet<>();
            String cur = sid;
            while (cur != null && visited.add(cur)) {
                XWPFStyle st = styles.getStyle(cur);
                if (st == null) break;
                CTStyle ct = st.getCTStyle();
                if (ct != null && ct.isSetPPr()) {
                    var ppr = ct.getPPr();
                    if (ppr.isSetNumPr() && ppr.getNumPr().isSetNumId()) {
                        BigInteger nid = ppr.getNumPr().getNumId().getVal();
                        if (nid != null && nid.signum() != 0) {
                            return true;
                        }
                    }
                }
                var basedOn = (ct != null && ct.isSetBasedOn()) ? ct.getBasedOn() : null;
                cur = (basedOn != null) ? basedOn.getVal() : null;
            }
            // 段落自身可能直接带 numPr（覆盖样式继承）
            return paragraphNumIdNonZero(p.getCTP());
        } catch (Exception e) {
            LOG.debug("判断段落是否自动编号失败（非致命）: {}", e.getMessage());
            return false;
        }
    }

    /** 段落级 numPr/numId 是否非零（即“参与某个列表自动编号”） */
    private static boolean paragraphNumIdNonZero(org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp) {
        if (ctp == null || !ctp.isSetPPr()) return false;
        CTPPr ppr = ctp.getPPr();
        if (ppr == null || !ppr.isSetNumPr()) return false;
        CTNumPr numPr = ppr.getNumPr();
        if (numPr == null || !numPr.isSetNumId()) return false;
        BigInteger nid = numPr.getNumId().getVal();
        return nid != null && nid.signum() != 0;
    }

    /** 去掉字符串中所有空格，用于容错匹配 */
    private static String normalizeSpaces(String s) {
        return s == null ? "" : s.replaceAll("\\s+", "");
    }


    /**
     * 从标题文本中提取编号，如 "2.2. 项目建设内容" -> "2.2"。
     * 兼容编号内部含空格的情况，如 "2.2.1 .1 消息通知渠道管理" -> "2.2.1.1"。
     */
    private static String extractNumberFromHeading(String headingText) {
        if (headingText == null || headingText.isEmpty()) return null;
        Matcher matcher = HEADING_NUMBER_PATTERN.matcher(headingText.trim());
        if (matcher.find()) {
            String number = matcher.group(1).replaceAll("\\s+", "");
            if (isValidSectionNumber(number)) {
                return number;
            }
        }
        return null;
    }

    /**
     * 检查字符串是否为合法的章节编号格式（如 "1", "1.1", "1.1.1"）
     */
    private static boolean isValidSectionNumber(String number) {
        if (number == null || number.isEmpty()) return false;
        return number.matches("\\d+(?:\\.\\d+)*");
    }

    /**
     * 替换标题段落中的编号文本
     *
     * 正确处理编号跨多个 run 的情形（例如自动编号 "3.11" 被拆成 run0="3."、run1="11 ..."）。
     * 也处理编号内部含空格的情形（如 "2.2.1 .1"）。
     * 算法：先用 {@link #HEADING_NUMBER_PATTERN} 从拼接后的全文中定位完整编号区间 [start, end)，
     * 再按 run 逐段处理：
     *   - 包含区间起点的 run：保留其起点之前的部分，并写入新编号；
     *   - 完全落在区间内的中间 run：清空（其文本属于旧编号）；
     *   - 包含区间终点的 run：仅保留其终点之后的部分（新编号已写入起点 run）。
     * 这样无论编号是否跨 run、是否含空格，都能精确替换且不残留任何旧数字。Run 的格式各自保留。
     */
    private static void replaceHeadingNumber(XWPFParagraph paragraph, String oldNumber, String newNumber) {
        List<XWPFRun> runs = paragraph.getRuns();
        if (runs.isEmpty()) {
            return;
        }

        // 拼接全部 run 文本，并记录每个 run 覆盖的字符区间 [start, end)
        StringBuilder full = new StringBuilder();
        int[] starts = new int[runs.size()];
        int[] ends = new int[runs.size()];
        for (int i = 0; i < runs.size(); i++) {
            String t = runs.get(i).getText(0);
            starts[i] = full.length();
            if (t != null) {
                full.append(t);
            }
            ends[i] = full.length();
        }

        String fullText = full.toString();

        // 兼容编号内部含空格（如 "2.2.1 .1" / "3.1.1.2.4 .1"）：
        // 按去空格后的文本与 oldNumber 匹配，再映射回原始字符区间 [numStart, numEnd)。
        String normalizedOld = oldNumber.replaceAll("\\s+", "");
        String normalizedFull = fullText.replaceAll("\\s+", "");
        if (!normalizedFull.startsWith(normalizedOld)) {
            return;
        }

        int numStart = 0;
        int numEnd = -1;
        int normalizedCount = 0;
        for (int i = 0; i < fullText.length(); i++) {
            if (!Character.isWhitespace(fullText.charAt(i))) {
                normalizedCount++;
            }
            if (normalizedCount == normalizedOld.length()) {
                numEnd = i + 1;
                break;
            }
        }
        if (numEnd < 0 || numEnd > fullText.length()) {
            return;
        }

        // 定位起点 run 与终点 run（编号可能跨越多个 run）
        int startRun = -1;
        int endRun = -1;
        for (int i = 0; i < runs.size(); i++) {
            if (startRun < 0 && numStart >= starts[i] && numStart < ends[i]) {
                startRun = i;
            }
            if (numEnd > starts[i] && numEnd <= ends[i]) {
                endRun = i;
                break;
            }
        }
        if (startRun < 0) {
            return;
        }
        if (endRun < 0) {
            endRun = startRun;
        }

        if (startRun == endRun) {
            // 编号完全落在单个 run 内：三段式替换（前 + 新编号 + 后）
            XWPFRun run = runs.get(startRun);
            String t = run.getText(0);
            if (t == null) {
                t = "";
            }
            int localStart = numStart - starts[startRun];
            int localEnd = numEnd - starts[startRun];
            run.setText(t.substring(0, localStart) + newNumber + t.substring(localEnd), 0);
        } else {
            // 编号跨越多个 run
            // 起点 run：保留起点之前部分，并写入新编号
            XWPFRun sRun = runs.get(startRun);
            String st = sRun.getText(0);
            if (st == null) {
                st = "";
            }
            int sLocal = numStart - starts[startRun];
            sRun.setText(st.substring(0, sLocal) + newNumber, 0);

            // 中间 run：整体清空（其文本属于旧编号的剩余部分）
            for (int i = startRun + 1; i < endRun; i++) {
                XWPFRun mRun = runs.get(i);
                if (mRun.getText(0) != null) {
                    mRun.setText("", 0);
                }
            }

            // 终点 run：仅保留终点之后部分
            XWPFRun eRun = runs.get(endRun);
            String et = eRun.getText(0);
            if (et != null) {
                int eLocal = numEnd - starts[endRun];
                eRun.setText(et.substring(eLocal), 0);
            }
        }
    }
}
