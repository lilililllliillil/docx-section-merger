package com.docxmerger.lint;

import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;

import java.math.BigInteger;
import java.util.ArrayList;
import java.util.ArrayDeque;
import java.util.List;
import java.util.Optional;
import java.util.regex.Pattern;

/**
 * 合并前预检（lint）模块：扫描源文档中"层级错乱的不规范标题"，
 * 必要时就地规范化为"正文文本"（outlineLvl=9），从根源上杜绝合并时的"章节膨胀"。
 *
 * <h2>核心检测规则（也是 2.docx 合并章节膨胀的根因）</h2>
 * 一个段落若同时满足以下三点，则判定为"误标正文标题"：
 * <ol>
 *   <li>经 {@link HeadingDetector#detectHeadingLevel} 得到的<strong>声明层级很浅</strong>
 *       （≤ {@value #SHALLOW_DECL_LEVEL}，即疑似顶层/二级章节）；</li>
 *   <li>它在文档中的<strong>物理嵌套深度却很深</strong>（≥ {@value #DEEP_NEST_THRESHOLD}，
 *       即埋在 3 级以上章节内部）；</li>
 *   <li>它的文本<strong>像正文说明而非章节标题</strong>（含约束性措辞/标点，或明显偏长）。</li>
 * </ol>
 * 这种"浅声明 + 深嵌套"的组合意味着该段落实为嵌套章节内的正文约束说明，却被标成了标题样式；
 * 合并到目标文档后会被提升为顶层大纲条目，造成章节数凭空增多。
 *
 * <p>注意：声明层级一律以 {@code detectHeadingLevel} 的<strong>有效层级</strong>为准
 * （文本编号 / 真实样式 / outlineLvl 任一信号），而不是只看显式样式名——
 * 对"全篇统一用 Heading1 样式、实际层级靠文本编号表达"的病理文档（如 2.docx）同样有效。</p>
 *
 * <h2>规范化（可选）</h2>
 * {@link #normalize} 把上述误标段落就地降级为"正文文本"（outlineLvl=9），保留其 HeadingN 视觉样式，
 * 但使其不再进入导航/目录、合并时不再被提升为顶层章节。幂等、只做减法。
 */
public class DocxLinter {

    /** 声明层级（detectHeadingLevel）≤ 该值且物理嵌套较深，视为可疑误标 */
    private static final int SHALLOW_DECL_LEVEL = 2;
    /** 物理嵌套深度 ≥ 该值才告警（避免误伤正常的同级小跳） */
    private static final int DEEP_NEST_THRESHOLD = 3;
    /** 文本长度超过该值（且非短章节标题）视为正文说明型标题 */
    private static final int LONG_TEXT_THRESHOLD = 12;

    /** 正文笔记型标题的文本信号：约束性措辞或句中标点 */
    private static final Pattern BODY_NOTE_HINT = Pattern.compile(
        "(符合|必须|应当|应该|需|如下|包括|例如|：|;|；|。|！|？|\\?|!|：)");

    /**
     * 小节标签关键词：正文内的小标题（如 "输入要素描述"、"功能描述"、"输出要素描述"、
     * "输入画面设计"）常含这些词。这类标签被标成浅层标题样式时，正是合并膨胀的隐患，
     * 应比纯正文更积极地识别为误标。不要包含过宽词（"功能""输入""输出"），以免误伤真实标题。
     */
    private static final String[] SUBLABEL_KEYWORDS = {
        "描述", "设计", "说明", "画面", "要素",
        "指标", "流程", "接口", "参数", "约束", "规则", "逻辑"
    };

    /**
     * 预检文档：扫描并产出所有"层级错乱的不规范标题"发现项。
     *
     * @param doc 已打开的源文档（只读扫描，不修改）
     * @return 发现项列表（按段落出现顺序）；无误标时可为空
     */
    public static List<LintFinding> lint(XWPFDocument doc) {
        List<LintFinding> findings = new ArrayList<>();
        List<XWPFParagraph> paras = doc.getParagraphs();

        // 栈：维护当前章节层级上下文（每元素 = {detectHeadingLevel 得到的层级, 段落索引}）。
        // 采用"弹栈到合适父级"的标准大纲栈模型，stack.size() 即"当前所处章节树的深度"。
        ArrayDeque<int[]> stack = new ArrayDeque<>();

        for (int i = 0; i < paras.size(); i++) {
            XWPFParagraph para = paras.get(i);
            Optional<Integer> det = HeadingDetector.detectHeadingLevel(para);
            if (det.isPresent()) {
                int lvl = det.get();
                // 弹栈前的栈深度 = 该段落"出现时"所处的章节树深度（误标 L1 会因此显示很深）
                int nestingDepth = stack.size() + 1;
                // 弹栈：清除所有层级 ≥ 当前层级的祖先，定位到正确的父章节
                while (!stack.isEmpty() && stack.peek()[0] >= lvl) {
                    stack.pop();
                }
                // 误标正文标题：浅声明 + 深嵌套 + 文本像正文说明/小节标签
                if (lvl <= SHALLOW_DECL_LEVEL && nestingDepth >= DEEP_NEST_THRESHOLD
                        && (looksLikeBodyNote(para) || hasBodyLabelKeyword(para))) {
                    findings.add(new LintFinding(
                        LintFinding.Severity.WARNING,
                        LintFinding.Type.MISLABELED_BODY_HEADING,
                        i, lvl, nestingDepth, para.getText(), para));
                }
                stack.push(new int[]{lvl, i});
            }
        }

        // 次检查：真实标题样式（HeadingN/标题N）但缺 outlineLvl —— 信息性，
        // 可能符合预期（如目标文档用 toc N 当章节标题），不阻断合并。
        for (int i = 0; i < paras.size(); i++) {
            XWPFParagraph para = paras.get(i);
            if (hasHeadingStyleButNoOutline(para)) {
                Optional<Integer> det = HeadingDetector.detectHeadingLevel(para);
                int lvl = det.orElse(0);
                findings.add(new LintFinding(
                    LintFinding.Severity.INFO,
                    LintFinding.Type.HEADING_WITHOUT_OUTLINE,
                    i, lvl, 0, para.getText(), para));
            }
        }
        return findings;
    }

    /**
     * 规范化：把预检发现的"误标正文标题"就地降级为"正文文本"（outlineLvl=9），
     * 保留其 HeadingN 视觉样式，但使其不再进入导航/目录、合并时不再被提升为顶层章节。
     *
     * <p>幂等、只做减法。仅处理 {@link LintFinding.Type#MISLABELED_BODY_HEADING} 类发现项。</p>
     *
     * @param doc 已打开的源文档（内存中修改，不读写文件）
     * @return 被规范化的段落数
     */
    public static int normalize(XWPFDocument doc) {
        return normalize(doc, lint(doc));
    }

    /**
     * 规范化（复用已计算的发现项）：避免对超大文档重复全量扫描。
     *
     * @param doc       已打开的源文档（内存中修改，不读写文件）
     * @param findings  已通过 {@link #lint} 计算出的发现项（通常来自 {@code lint(doc)}）
     * @return 被规范化的段落数
     */
    public static int normalize(XWPFDocument doc, List<LintFinding> findings) {
        int fixed = 0;
        for (LintFinding f : findings) {
            if (f.type != LintFinding.Type.MISLABELED_BODY_HEADING) continue;
            try {
                XWPFParagraph p = f.paragraph;
                if (p == null) continue;
                CTP ctp = p.getCTP();
                if (ctp == null) continue;
                if (!ctp.isSetPPr()) ctp.addNewPPr();
                CTPPr pPr = ctp.getPPr();
                CTDecimalNumber ol = pPr.isSetOutlineLvl()
                        ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
                ol.setVal(BigInteger.valueOf(9)); // Word "正文文本"：不进目录/导航
                fixed++;
            } catch (Exception ignored) {
                // 单个段落处理失败不影响其余
            }
        }
        return fixed;
    }

    // ==================== 启发式辅助 ====================

    /**
     * 文本是否"像正文说明而非章节标题"：含约束性措辞/句中标点，或明显偏长。
     * 短章节标题（如 "2 术语定义"、"1.1 范围"）不会被命中，从而避免误伤真实章节。
     */
    private static boolean looksLikeBodyNote(XWPFParagraph para) {
        String t = para.getText();
        if (t == null) return false;
        String text = t.trim();
        if (text.isEmpty()) return false;
        if (BODY_NOTE_HINT.matcher(text).find()) return true;
        return text.length() > LONG_TEXT_THRESHOLD;
    }

    /** 文本是否含小节标签关键词（"输入要素描述"、"功能描述" 等正文小标题特征） */
    private static boolean hasBodyLabelKeyword(XWPFParagraph para) {
        String t = para.getText();
        if (t == null) return false;
        String text = t.trim();
        if (text.isEmpty()) return false;
        for (String kw : SUBLABEL_KEYWORDS) {
            if (text.contains(kw)) return true;
        }
        return false;
    }

    /** 段落使用真实标题样式（HeadingN/标题N）但缺少 outlineLvl */
    private static boolean hasHeadingStyleButNoOutline(XWPFParagraph para) {
        try {
            String styleId = para.getStyle();
            if (styleId == null || styleId.isEmpty()) return false;
            if (HeadingDetector.matchHeadingStyle(styleId).isEmpty()) {
                String name = styleName(para, styleId);
                if (name == null || HeadingDetector.matchHeadingStyle(name).isEmpty()) return false;
            }
            CTP ctp = para.getCTP();
            return !(ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl());
        } catch (Exception e) {
            return false;
        }
    }

    private static String styleName(XWPFParagraph para, String styleId) {
        try {
            CTStyles styles = para.getDocument().getStyle();
            if (styles == null) return null;
            for (CTStyle s : styles.getStyleList()) {
                if (styleId.equals(s.getStyleId()) && s.isSetName()) {
                    return s.getName().getVal();
                }
            }
        } catch (Exception ignored) {
        }
        return null;
    }
}
