package com.docxmerger.util;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTNumPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.parser.SectionTreeBuilder;

import java.math.BigInteger;
import java.util.ArrayDeque;
import java.util.Deque;
import java.util.LinkedHashSet;
import java.util.Set;
import java.util.regex.Pattern;

/**
 * 解决“双重编号”问题（真正根因）：
 *
 * 目标文档 4.docx 的标题样式链为：
 *   heading 4(id=6) -> heading 1(id=3, numPr numId=1)
 *   heading 3(id=5) -> heading 2(id=4) -> heading 1(id=3, numPr numId=1)
 *   heading 2(id=4) -> heading 1(id=3, numPr numId=1)
 * 即 heading 1 在【样式级】带 numPr/numId=1，且 heading 2/3/4 都通过 basedOn 继承到
 * 这个 numId=1 自动编号。原始 4.docx 标题文本本身【不含】编号，Word 只显示样式自动
 * 编号（如 “1.3 参考资料”），这是正确的。
 *
 * 但合并/重编号流程会把层级编号“写进标题文本”（如 “1.2海易办移动端升级”“1.1. 编写目的”），
 * 于是“文本编号(1.2)” + “样式继承自动编号(1.2.)” 叠加 = 双重编号
 * （Word 渲染为 “1.2. 1.2海易办移动端升级”）。
 *
 * 修复策略（已用 Word 真实渲染验证有效）：
 *   凡是“文本以层级编号开头”的【真实标题段落】（有 outlineLvl 且层级 < 9，或标准标题样式），
 *   强制在【段落级】写 w:numPr/w:numId w:val="0"。
 *   OOXML 中 numId=0 的标准语义是“该段落不参与任何列表编号”，可覆盖 basedOn 继承的
 *   numId=1，从而关闭样式自动编号，编号仅由文本提供。
 *   文本【不含】编号的真实标题（如重编号后仍未写编号的标题）保持不动，继续靠样式
 *   自动编号显示序号——这正是它需要的；若此前被误写成 numId=0 则还原，恢复自动编号。
 *
 * 遍历策略（关键！）：
 *   必须基于 XWPFDocument.getParagraphs() 的【实时段落文本】判断，不能依赖 SectionTreeBuilder
 *   的标题文本。原因：
 *   1) HeadingRenumberer 在树构建【之后】改写段落文本写入编号，SectionTreeBuilder 捕获的
 *      标题文本/编号是旧的（甚至无编号），导致基于树的判断把“已写编号的标题”误判为“无编号”
 *      而跳过——这正是此前 43 个标题双重编号回归的根因；
 *   2) 单元测试/核验工具同样基于 getParagraphs() 读取“真实落盘文本”断言，fix 与断言必须
 *      看同一份文本，否则断言永远无法与 fix 对齐。
 *   为保证覆盖率，先遍历 getParagraphs()（与断言一致），再用树补回 getParagraphs() 可能遗漏
 *   的标题段落（如个别 SDT/嵌套容器），按 CTP 去重。
 *   调用时机：MergeExecutor 在“write->reload 再 fix”的兜底路径上调用本方法，此时
 *   getParagraphs() 返回的对象与 write() 实际序列化的对象完全一致，numId=0 才会真正落地。
 * 幂等，可安全在规范化/重编号后多次调用。
 */
public final class HeadingNumberingFixer {
    private static final Logger LOG = LoggerFactory.getLogger(HeadingNumberingFixer.class);

    /**
     * 标题文本开头的层级编号：如 "1.2.3 "、"1.1. "、"3.3." 、"1.2.1首页"（编号后直接接汉字）等。
     * 兼容 WPS/中文文档中编号后无空格直接接标题的情况。
     * 允许编号以一个英文句点结尾（"1.2." / "3.3." 这类源文档编号写法），也允许句点后直接接汉字/字母/空格/$。
     */
    private static final Pattern HEADING_NUMBER = Pattern.compile(
        "^\\s*(\\d+(?:\\.\\d+)*)\\.?(?:\\s|$|(?=[\\u4e00-\\u9fa5A-Za-z$]))");

    private HeadingNumberingFixer() {}

    /**
     * 对文档做双重编号修复：基于实时段落文本，给“文本含层级编号的真实标题”写 numId=0，
     * 给“文本不含编号的真实标题”还原（若被误置 numId=0 则移除），其余段落不动。
     */
    public static void fix(XWPFDocument doc) {
        int forced = 0, restoredAuto = 0, skippedNonHeading = 0;
        Set<CTP> processed = new LinkedHashSet<>();

        // 主遍历：实时段落（与断言/核验同一视角）
        for (XWPFParagraph p : doc.getParagraphs()) {
            if (!HeadingDetector.isRealHeading(p)) {
                skippedNonHeading++;
                continue;
            }
            processed.add(p.getCTP());
            if (applyToHeading(p)) forced++;
        }

        // 覆盖补充：树中可能存在但 getParagraphs() 未列举的标题段落（极少数嵌套容器）
        SectionNode root = SectionTreeBuilder.build(doc);
        Deque<SectionNode> stack = new ArrayDeque<>();
        stack.push(root);
        while (!stack.isEmpty()) {
            SectionNode node = stack.pop();
            for (SectionNode child : node.getChildren()) {
                stack.push(child);
            }
            XWPFParagraph p = node.getHeadingParagraph();
            if (p == null) continue;
            if (!HeadingDetector.isRealHeading(p)) continue;
            if (!processed.add(p.getCTP())) continue;
            if (applyToHeading(p)) forced++;
        }

        LOG.warn("[HeadingNumberingFixer] finished: forcedNumId0={} (text-numbered headings -> numId=0), "
            + "restoredAuto={} (removed stale numId=0, keep style auto-number), skippedNonHeading={}",
            forced, restoredAuto, skippedNonHeading);
    }

    /**
     * 对单个真实标题应用双重编号修复规则，返回是否执行了“强制 numId=0”。
     * - 文本以层级编号开头：确保段落级 numId=0（关闭继承的样式自动编号）
     * - 文本不以编号开头：若此前被误写成 numId=0，则移除该 numPr 以恢复样式自动编号
     */
    private static boolean applyToHeading(XWPFParagraph p) {
        String text = p.getText();
        if (text == null) return false;
        String trimmed = text.trim();
        boolean textNumbered = HEADING_NUMBER.matcher(trimmed).find();
        boolean hasNumId0 = hasParaNumIdZero(p.getCTP());
        if (textNumbered) {
            if (!hasNumId0) {
                setNumIdZero(p);
                return true;
            }
            return false;
        } else {
            // 文本无编号：必须保留样式自动编号。若被误写成 numId=0，移除以恢复。
            if (hasNumId0) {
                removeNumPr(p);
            }
            return false;
        }
    }

    /** 段落级 numPr/numId 是否为 0（即“不参与任何列表编号”）。 */
    private static boolean hasParaNumIdZero(CTP ctp) {
        if (ctp == null || !ctp.isSetPPr()) return false;
        CTPPr pPr = ctp.getPPr();
        if (pPr == null || !pPr.isSetNumPr()) return false;
        CTNumPr numPr = pPr.getNumPr();
        if (numPr == null || !numPr.isSetNumId()) return false;
        BigInteger v = numPr.getNumId().getVal();
        return v != null && BigInteger.ZERO.equals(v);
    }

    /**
     * 把段落级 numPr 的 numId 置 0（覆盖 basedOn 继承的样式级 numId）。
     * 若段落级已有 numPr 则保留 ilvl 仅改 numId；否则创建 numPr。
     */
    private static void setNumIdZero(XWPFParagraph p) {
        CTP ctp = p.getCTP();
        if (!ctp.isSetPPr()) ctp.addNewPPr();
        CTPPr pPr = ctp.getPPr();

        CTNumPr numPr;
        if (pPr.isSetNumPr()) {
            numPr = pPr.getNumPr();
        } else {
            numPr = pPr.addNewNumPr();
        }
        CTDecimalNumber numId = numPr.isSetNumId() ? numPr.getNumId() : numPr.addNewNumId();
        numId.setVal(BigInteger.ZERO);
    }

    /** 移除段落级 numPr（恢复样式继承的自动编号），保留其余 pPr 设置。 */
    private static void removeNumPr(XWPFParagraph p) {
        CTP ctp = p.getCTP();
        if (!ctp.isSetPPr()) return;
        CTPPr pPr = ctp.getPPr();
        if (pPr != null && pPr.isSetNumPr()) {
            pPr.unsetNumPr();
        }
    }
}
