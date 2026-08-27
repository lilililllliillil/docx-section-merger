package com.docxmerger.normalizer;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTR;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.math.BigInteger;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 源文档标题样式预规范化器。
 *
 * <p>解决的核心问题：许多源文档（尤其是从 WPS / 在线编辑器导出的文档）存在严重的样式混乱 ——
 * 真实章节标题带有微弱的 run 级格式化（甚至比正文还小），而正文中的小节描述（如“输入要素描述”、
 * “输入画面设计”）却带着<strong>加粗 / 大字号</strong>等“标题化”的 run 格式化。合并到目标文档后，
 * 这些伪标题的 rPr 完全存活（因为它们不是标题段落，stripHeadingRunFormatting 跳过它们），
 * 导致合并输出中“正文伪标题比章节标题还醒目”的视觉不一致。</p>
 *
 * <p>本规范器的策略是“先净化源文档，再合并”：</p>
 * <ol>
 *   <li><b>真实标题</b>（HeadingDetector 可识别）：清除全部 run 级直接格式化（rPr），
 *       使其在合并后纯粹继承目标文档的 HeadingN 样式。</li>
 *   <li><b>伪标题</b>（正文段落但带标题化格式）：检测并降级 —— 清除加粗 / 大字号等
 *       使其“看起来像标题”的 run 属性，恢复为普通正文外观。</li>
 * </ol>
 *
 * <p><b>重要设计约束（踩坑结论）：</b>绝不可把“带 Heading 样式 / outlineLvl 的段落”降级为普通正文。
 * 在用户的真实文档（3.docx / 4.docx）中，诸如“输入要素描述”“功能描述”这类小节标签正是以
 * Heading 样式 / outlineLvl 参与构建章节树的<strong>结构性标题</strong>；一旦摘掉其标题身份，
 * 章节树会整体塌缩、合并时提取不到任何元素（整篇文档变为只有底文档），后果比视觉不一致更严重。
 * 因此本类仅做“减法清理 rPr”，保持标题层级与结构完全不变。</p>
 *
 * <p>设计原则：</p>
 * <ul>
 *   <li>只做减法（清除/降低格式化），不做加法（不提升任何段落为标题），保证安全性。</li>
 *   <li>幂等：多次调用结果相同。</li>
 *   <li>对标准样式的干净文档几乎无效果（没有多余 rPr 可清），零副作用。</li>
 * </ul>
 */
public class SourceHeadingNormalizer {

    private static final Logger LOG = LoggerFactory.getLogger(SourceHeadingNormalizer.class);

    /** 正文最大字数阈值：超过此长度的段落不考虑为伪标题 */
    private static final int PSEUDO_HEADING_MAX_LENGTH = 120;

    /** 短文本阈值：短文本 + 加粗/大字号 更可能是伪标题 */
    private static final int SHORT_TEXT_THRESHOLD = 60;

    /**
     * 字号判定阈值（单位：half-points）。
     * Word 中 24 = 12pt（常见正文字号），超过此值视为“偏大”；
     * 26 = 13pt 以上视为“明显大于正文”，是强信号。
     */
    private static final int LARGE_FONT_SZ_THRESHOLD = 26; // >13pt

    /** run 占比阈值：超过一半的 run 有突出格式化时触发降级 */
    private static final double FORMATTED_RUN_RATIO = 0.5;

    /** 短标签型标题的最大文本长度（超过此长度不认为是小节标签） */
    private static final int SHORT_LABEL_MAX_LENGTH = 12;

    /**
     * 小节标签关键词：以“标题样式 / 大纲级别”存在、但文本是“被错误标成顶层标题的小节标签”
     * （如 "输入要素描述"、"功能描述"、"输出要素描述"、"输入画面设计"）时，应将其层级下调，
     * 使其不再比真实章节标题更醒目。仅作“降一级”用，不影响结构性。
     * 不要包含过宽词（"功能""输入""输出"等），以免误伤真实标题（"首页功能集合"等）。
     */
    private static final String[] SUBLABEL_KEYWORDS = {
            "描述", "设计", "说明", "画面", "要素",
            "指标", "流程", "接口", "参数", "约束", "规则", "逻辑"
    };

    /**
     * 误标顶层短标签的“硬信号”前缀：以“数字 + 中文顿号（、）”开头的标题，
     * 如 "2、输入要素描述"、"3、功能描述"、"5、输入要素描述"。
     *
     * <p>为什么是顿号？真实章节采用“点/空格”编号（"13. 输出要素描述"、"3 海易办移动端升级"）
     * 或无编号（"总体设计"、"首页功能集合"）；唯独“小节/标签型枚举”才会用中文顿号
     * （"2、输入要素描述"）。源文档里把这些顿号枚举标签错误地标成一级标题，正是合并后
     * 它们比真实深层章节更醒目的根因。故以 {@code ^\d+[、]} 作为识别锚点，避免误伤
     * "总体设计" 这类真实顶层章节。</p>
     */
    private static final Pattern ENUMERATED_LABEL_PREFIX =
            Pattern.compile("^\\d+[、]");

    private SourceHeadingNormalizer() {} // 工具类，禁止实例化

    /**
     * 对源文档执行标题样式预规范化。
     *
     * <p>应在合并流程中、源文档打开后、ElementCopier 拷贝之前调用。
     * 对同一文档多次调用是安全的（幂等）。</p>
     *
     * <p>核心职责：</p>
     * <ul>
     *   <li>真实标题：清除 run 级直接格式化（rPr），使其在合并后纯粹继承目标文档 HeadingN 样式。</li>
     *   <li>正文内小标题（伪标题）：<strong>保留</strong>其视觉格式（加粗/字号），仅移除可能存在的
     *       outlineLvl，防止它们被误判为章节标题并进入导航目录。</li>
     * </ul>
     *
     * @param doc 已打开的源文档（内存中修改，不读写文件）
     * @return 规范化统计信息 [标题清理数, 正文小标题 outlineLvl 移除数]
     */
    public static int[] normalize(XWPFDocument doc) {
        int headingsCleaned = 0;
        int pseudoHeadingsDemoted = 0;

        // 注：标题“层级校正”（normalizeHeadingLevels）已不再在本方法内调用，
        // 改由合并流水线（MergeExecutor）在 normalize 之后单独调用。
        // 原因：层级校正会为章节树识别出的标题写入 HeadingN 样式 / outlineLvl，
        // 这会和下方“正文小标题保留格式”逻辑冲突——被提升的伪标题会被误判为真实标题、
        // 走“清 rPr”路径，从而破坏正文小标题的视觉样式。
        // 二者职责分离后：本方法只清真实标题 rPr / 移除伪标题 outlineLvl；
        // 层级校正交由合并环节负责。

        for (XWPFParagraph para : doc.getParagraphs()) {
            CTP ctp = para.getCTP();
            if (ctp == null || ctp.getRList().isEmpty()) continue;

            // ---- 1. 真实标题（Heading 样式 / outlineLvl）----
            if (HeadingDetector.isRealHeading(para)) {
                // 清除全部 run 级直接格式化（rPr），使其在合并后纯粹继承目标文档的 HeadingN 样式。
                // 注意：这里只清 rPr，绝不改动标题的 pStyle / outlineLvl（层级由合并环节统一推导）。
                if (stripAllRunFormatting(ctp)) {
                    headingsCleaned++;
                }
                continue;
            }

            // ---- 2. 非标题段落：处理正文内小标题（伪标题）----
            if (isPseudoHeading(para)) {
                // 这些段落是正文里的小标题（如 "1. 输入要素描述"、"输入画面设计"），
                // 不是章节标题，不应出现在导航目录中；但用户需要保留其视觉格式（加粗/字号），
                // 因此只移除可能存在的 outlineLvl，绝不清理 run 级格式化。
                if (removeOutlineLvl(para)) {
                    pseudoHeadingsDemoted++;
                }
            }
        }

        if (headingsCleaned > 0 || pseudoHeadingsDemoted > 0) {
            LOG.info("[SourceHeadingNormalizer] 源文档标题样式预规范化完成: "
                    + "清理 {} 个标题的run格式, 移除 {} 个正文小标题的outlineLvl",
                    headingsCleaned, pseudoHeadingsDemoted);
        } else {
            LOG.debug("[SourceHeadingNormalizer] 源文档无需规范化（标题无残留rPr，无伪标题）");
        }

        return new int[]{headingsCleaned, pseudoHeadingsDemoted};
    }

    /**
     * 章节级预处理（大文件优化核心）：仅对传入的"定位到的源章节内的段落"做规范化，
     * 不再遍历整篇源文档。用于合并只提取源文档极少数章节的场景——
     * 例如从 243MB 的源文档仅提取十几个小章节时，整篇扫描是巨大的浪费。
     *
     * <p>语义与 {@link #normalize(XWPFDocument)} 对"被提取章节内段落"的处理完全一致
     * （真实标题清 rPr、伪标题移除 outlineLvl），仅把作用范围从整篇收敛到章节。
     * 未参与合并的其他章节不会被处理，但那些内容本就不会进入产物，故产物结果等价。</p>
     *
     * @param paragraphs 源章节内的全部段落（含表格内段落，由调用方递归收集）
     * @return 规范化统计信息 [标题清理数, 正文小标题 outlineLvl 移除数]
     */
    public static int[] normalize(java.util.Collection<XWPFParagraph> paragraphs) {
        int headingsCleaned = 0;
        int pseudoHeadingsDemoted = 0;
        for (XWPFParagraph para : paragraphs) {
            CTP ctp = para.getCTP();
            if (ctp == null || ctp.getRList().isEmpty()) continue;
            if (HeadingDetector.isRealHeading(para)) {
                if (stripAllRunFormatting(ctp)) headingsCleaned++;
                continue;
            }
            if (isPseudoHeading(para)) {
                if (removeOutlineLvl(para)) pseudoHeadingsDemoted++;
            }
        }
        if (headingsCleaned > 0 || pseudoHeadingsDemoted > 0) {
            LOG.info("[SourceHeadingNormalizer] 章节级预处理: 清理 {} 个标题rPr, "
                    + "移除 {} 个伪标题outlineLvl", headingsCleaned, pseudoHeadingsDemoted);
        }
        return new int[]{headingsCleaned, pseudoHeadingsDemoted};
    }

    // ==================== 标题层级校正 ====================

    /**
     * 按章节树的位置层级，把源文档所有标题统一写成标准 HeadingN 样式 + 正确的 outlineLvl。
     *
     * <p>核心目的：让 ElementCopier.adjustHeadingLevel 在平移层级时拿到正确的“当前层级”。
     * 病理文档（如从 2.docx 复制来的 5.docx）标题层级不自洽（pStyle 为纯数字 ID 如 "7"、
     * 或完全没有样式/大纲级别），仅靠正文 "1. " 前导编号被 HeadingDetector 文本模式误判为 level 1，
     * 导致 adjustHeadingLevel 用错误“当前层级”平移、深层小节标签塌缩成一级标题。
     * 用章节树的位置层级（最一致、最可信的信号）重写每个标题的 outlineLvl / pStyle 即可修正。</p>
     *
     * <p><b>调用时机约束：</b>必须在 {@link #normalize(XWPFDocument)}（伪标题降级）之后调用。
     * 合并流水线（MergeExecutor）正是如此编排：先降级伪标题（去掉其加粗/大字号 rPr），
     * 再统一校正层级。这样被降级的伪标题在合并时仍作为结构性子标题按树位置正确平移，
     * 而纯正文伪标题也不会被错误地提升到一级标题。本方法对干净文档是幂等的，零副作用。</p>
     */
    public static void normalizeHeadingLevels(XWPFDocument doc) {
        try {
            SectionNode root = SectionTreeBuilder.build(doc);
            applyTreeLevel(root);
        } catch (Exception e) {
            LOG.debug("[SourceHeadingNormalizer] 章节树构建失败，跳过层级校正: {}", e.getMessage());
        }
    }

    /**
     * 章节级层级校正（大文件优化核心）：用"已缓存的源树算出的章节→层级"映射，
     * 仅校正被提取源章节内的标题，不再为整篇源文档重新 build 章节树并全树递归。
     *
     * <p>与 {@link #normalizeHeadingLevels(XWPFDocument)} 对被提取章节的处理完全等价：
     * 对每个标题段落，按其树位置层级写入标准 HeadingN 样式 + 正确 outlineLvl；
     * 对"非真实标题"的树节点段落（文本编号伪标签）则仅移除 outlineLvl。
     * 调用方传入的 levelByParagraph 来自已为"定位章节"构建一次的源树，故零额外全篇扫描。</p>
     *
     * @param levelByParagraph 章节内"标题段落 → 其在源树中的层级"映射
     */
    public static void normalizeHeadingLevels(java.util.Map<XWPFParagraph, Integer> levelByParagraph) {
        for (java.util.Map.Entry<XWPFParagraph, Integer> e : levelByParagraph.entrySet()) {
            XWPFParagraph p = e.getKey();
            int level = e.getValue();
            if (level < 1 || level > 9) continue;
            if (!shouldCorrectHeadingLevel(p)) {
                removeOutlineLvl(p);
                continue;
            }
            try {
                CTP ctp = p.getCTP();
                if (!ctp.isSetPPr()) ctp.addNewPPr();
                CTPPr pPr = ctp.getPPr();
                if (!pPr.isSetPStyle()) {
                    pPr.addNewPStyle().setVal("Heading" + level);
                } else {
                    pPr.getPStyle().setVal("Heading" + level);
                }
                CTDecimalNumber ol = pPr.isSetOutlineLvl()
                        ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
                ol.setVal(BigInteger.valueOf(level - 1));
            } catch (Exception ignored) {
                // 单个标题校正失败不影响其余
            }
        }
    }

    /** 递归地把章节树中每个标题段落的 outlineLvl / pStyle 校正为其树位置层级。
     *
     * <p>重要：仅对<strong>有标题属性</strong>的段落执行校正（见 {@link #shouldCorrectHeadingLevel}），
     * 跳过纯文本编号模式检测到的正文标签（如 "1. 输入要素描述"、"输入画面设计"）。
     * 这类标签在源文档中是 Normal 样式的加粗正文，被 SectionTreeBuilder 以文本模式误收入树，
     * 但不应被提升为 HeadingN 样式 —— 否则合并后会成为导航窗格中的独立章节节点，
     * 且被套用目标文档的 HeadingN 样式导致格式异常（字号/字体与周围正文不一致）。 */
    private static void applyTreeLevel(SectionNode node) {
        for (SectionNode child : node.getChildren()) {
            XWPFParagraph p = child.getHeadingParagraph();
            if (p != null) {
                int level = child.getHeadingLevel();
                if (level >= 1 && level <= 9) {
                    // 仅对"有标题属性"的段落校正层级；
                    // 纯文本编号模式检测到的正文标签（如 "1. 输入要素描述"）跳过，
                    // 保持为普通正文段落，避免被提升为导航窗格章节节点。
                    if (!shouldCorrectHeadingLevel(p)) {
                        // 显式将样式归一化为 Normal：确保后续所有环节（ElementCopier 拷贝、
                        // SectionTreeBuilder 重构建、HeadingRenumberer 重编号）都一致地将此段落
                        // 视为正文。某些源文档中这些标签使用非 Normal 的自定义样式 ID，
                        // 仅靠清除 rPr 不足以阻止文本编号策略将其识别为标题。
                        removeOutlineLvl(p);
                        applyTreeLevel(child);
                        continue;
                    }
                    try {
                        CTP ctp = p.getCTP();
                        if (!ctp.isSetPPr()) ctp.addNewPPr();
                        CTPPr pPr = ctp.getPPr();
                        // 统一为标准 HeadingN 命名样式（即便源是纯数字 ID "7" 或缺失）
                        if (!pPr.isSetPStyle()) {
                            pPr.addNewPStyle().setVal("Heading" + level);
                        } else {
                            pPr.getPStyle().setVal("Heading" + level);
                        }
                        // 校正 outlineLvl（层级最可信信号，adjustHeadingLevel 依赖它）
                        CTDecimalNumber ol = pPr.isSetOutlineLvl()
                                ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
                        ol.setVal(BigInteger.valueOf(level - 1));
                    } catch (Exception ignored) {
                        // 单个标题校正失败不影响其余
                    }
                }
            }
            applyTreeLevel(child);
        }
    }

    /**
     * 判断一个段落是否应该被校正标题层级（写入 HeadingN + outlineLvl）。
     *
     * <p>校正条件（满足任一即校正）：</p>
     * <ol>
     *   <li>{@link HeadingDetector#isRealHeading} 返回 true —— 段落已有 HeadingN 命名样式、
     *       中文"标题N"样式名、或显式 outlineLvl，是明确的结构性标题。</li>
     *   <li>pStyle 是纯数字 ID（如 "7"、"3"）—— 病理文档中损坏的标题样式
     *       （本应是 "Heading7" 但存成了数字 ID），需要修复为标准 HeadingN。</li>
     * </ol>
     *
     * <p>不校正的情形：Normal/正文样式、无 outlineLvl、无非数字 pStyle ——
     * 这类段落是纯靠文本编号模式（"1. xxx"）被 SectionTreeBuilder 误收入树的正文标签，
     * 如 "1. 输入要素描述"、"输入画面设计"。它们应保持为正文段落。</p>
     */
    private static boolean shouldCorrectHeadingLevel(XWPFParagraph p) {
        // 条件1：已是真实标题（HeadingN / 标题N / outlineLvl）
        if (HeadingDetector.isRealHeading(p)) return true;

        // 条件2：pStyle 为纯数字 ID（病理文档中损坏的标题样式引用）
        try {
            CTP ctp = p.getCTP();
            if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetPStyle()) {
                String val = ctp.getPPr().getPStyle().getVal();
                if (val != null && val.matches("^\\d+$")) return true;
            }
        } catch (Exception ignored) {}

        return false;
    }

    /**
     * 仅移除段落的 outlineLvl，不改变 pStyle 和 run 级格式。
     *
     * <p>用于被 {@link #shouldCorrectHeadingLevel} 判定为"非标题"的树节点段落：
     * 这些段落是纯靠文本编号模式（如 "1. 输入要素描述"）被 SectionTreeBuilder 误收入树的
     * 正文内小标题。移除 outlineLvl 可防止它们进入导航目录；保留 pStyle 和 rPr
     * 可维持其原有的视觉样式（加粗/字号），避免合并后变成普通正文。</p>
     */
    private static boolean removeOutlineLvl(XWPFParagraph p) {
        try {
            CTP ctp = p.getCTP();
            if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
                ctp.getPPr().unsetOutlineLvl();
                return true;
            }
        } catch (Exception ignored) {
            // 单个段落处理失败不影响其余
        }
        return false;
    }

    // ==================== 伪标题检测 ====================

    /**
     * 检测一个非标题段落是否为“伪标题”（即：看起来像标题的正文段落）。
     *
     * <p>使用 POI 高层 XWPFRun API 检测格式化属性（可靠地读取 setBold/setFontSize 等设置的值），
     * 兼容 POI 延迟创建 rPr 的行为。</p>
     *
     * <p>此外，若段落已被显式标记为“正文小标题”（HeadingN 样式 + outlineLvl>=9），
     * 即使 run 级直接格式化已被清除，也继续识别为伪标题。这使得合并后的正文小标题
     * 可以套用目标文档 HeadingN 样式、保持目录不可见，同时后续章节树重建时不会
     * 被误判为章节节点。</p>
     */
    public static boolean isPseudoHeading(XWPFParagraph para) {
        String text = para.getText().trim();
        if (text.isEmpty() || text.length() > PSEUDO_HEADING_MAX_LENGTH) return false;

        // 真实标题（Heading 命名样式或显式 outlineLvl<9）永远不是伪标题；
        // 用 isRealHeading（仅样式/outline，不含文本编号推断）以区分
        // “带编号的正文伪标题”（如 "1. 输入要素描述"）与真正的章节标题。
        if (HeadingDetector.isRealHeading(para)) return false;

        // 已被显式标记为“正文小标题”：HeadingN 样式 + outlineLvl>=9（Word 正文文本）
        if (isBodyHeadingStyle(para)) return true;

        CTP ctp = para.getCTP();
        if (ctp == null) return false;

        var runs = ctp.getRList();
        if (runs.isEmpty()) return false;

        // 优先使用 POI XWPFRun 包装器检测（能读取 POI 内部模型中的属性值）
        int boldRuns = 0;
        int largeFontRuns = 0;
        int totalFormattedRuns = 0;

        for (CTR ctr : runs) {
            FormattingStrength strength = assessRunFormatting(ctr, para);
            if (strength == FormattingStrength.BOLD) boldRuns++;
            if (strength == FormattingStrength.LARGE_FONT) largeFontRuns++;
            if (strength != FormattingStrength.NONE) totalFormattedRuns++;
        }

        int totalRuns = runs.size();

        // 条件 A: 加粗 + 短文本（最常见的伪标题模式："1. 输入要素描述"、"输入画面设计"）
        if (boldRuns > 0 && text.length() <= SHORT_TEXT_THRESHOLD) return true;

        // 条件 B: 大字号 + 短文本
        if (largeFontRuns > 0 && text.length() <= SHORT_TEXT_THRESHOLD) return true;

        // 条件 C: 超过一半 run 有突出格式化 + 中等长度文本
        if (totalFormattedRuns >= totalRuns * FORMATTED_RUN_RATIO
                && text.length() <= SHORT_TEXT_THRESHOLD + 20) return true;

        return false;
    }

    /**
     * 判断段落是否已被显式标记为“正文小标题”：直接 outlineLvl >= 9（Word 中的“正文文本”）。
     *
     * <p>这种标记由 {@link com.docxmerger.copier.ElementCopier} 在合并时写入：
     * 正文小标题套用目标文档的标题样式（可能是自定义样式 ID 如 "9"/"6"，而非标准 HeadingN）
     * 以获得与目标同级标题一致的视觉外观，同时靠 outlineLvl=9 保证不出现在目录/导航中。
     * 因此识别标记只依赖 outlineLvl>=9，不再要求样式名为 HeadingN/标题N——
     * 否则合并后使用自定义标题样式的正文小标题会被误判为真实章节标题、进入章节树节点。</p>
     *
     * <p>注：Word 中 outlineLvl=9 专用于表示“正文文本”，真实标题的 outlineLvl 永远在 0-8，
     * 故“outlineLvl>=9”是这类正文小标题唯一且可靠的判别信号，不会误伤普通正文
     * （普通正文通常不显式设置 outlineLvl）。</p>
     */
    private static boolean isBodyHeadingStyle(XWPFParagraph para) {
        try {
            CTP ctp = para.getCTP();
            if (ctp == null || !ctp.isSetPPr()) return false;
            CTPPr pPr = ctp.getPPr();
            if (!pPr.isSetOutlineLvl()) return false;
            long val = pPr.getOutlineLvl().getVal().longValue();
            return val >= 9;
        } catch (Exception ignored) {
        }
        return false;
    }

    /** 单个 run 的格式化强度评估 */
    enum FormattingStrength {
        NONE,           // 无突出格式化或仅有弱格式化（颜色、下划线等）
        BOLD,           // 加粗
        LARGE_FONT      // 大字号（>13pt）
    }

    /**
     * 评估单个 run 的 rPr 格式化强度。
     * 优先使用 POI 高层 XWPFRun API（isBold / getFontSizeAsDouble），
     * 可靠读取 setBold / setFontSize 等设置的值，并兼容 POI 延迟创建 rPr 的行为
     * （直接读 getRPr().xmlText() 对自闭合 &lt;w:b/&gt; 等元素不可靠）。
     * 只关注“使文本看起来像标题”的属性：加粗、大字号（&gt;13pt）。
     * 忽略颜色、斜体、下划线、删除线等不影响层级视觉关系的属性。
     */
    private static FormattingStrength assessRunFormatting(CTR ctr, XWPFParagraph para) {
        XWPFRun run = new XWPFRun(ctr, para);

        boolean hasBold = Boolean.TRUE.equals(run.isBold());
        Double sz = run.getFontSizeAsDouble();
        boolean hasLargeFont = sz != null && sz * 2 > (double) LARGE_FONT_SZ_THRESHOLD;

        if (hasLargeFont) return FormattingStrength.LARGE_FONT;
        if (hasBold) return FormattingStrength.BOLD;
        return FormattingStrength.NONE;
    }

    // ==================== 顶层短标签标题检测 ====================

    /**
     * 判断一个<strong>真实顶层（level 1）标题</strong>是否为“被错误标成一级的小节标签”，
     * 需要在合并时下沉一级（由 {@code MergeExecutor} 通过 levelDelta+1 实现），
     * 使其不再比真实深层章节更醒目。
     *
     * <p>判定条件（全部满足）：</p>
     * <ol>
     *   <li>段落确实处于顶层（detectHeadingLevel == 1）；</li>
     *   <li>文本较短（≤ {@link #SHORT_LABEL_MAX_LENGTH} 字符）——真实长章节标题不会命中；</li>
     *   <li>文本以<strong>顿号枚举编号</strong>开头（{@link #ENUMERATED_LABEL_PREFIX}，
     *       如 "2、输入要素描述"）——这是误标标签的硬信号；真实章节用“点/空格”编号
     *       （"13. 输出要素描述"、"3 海易办移动端升级"）或无编号（"总体设计"），均不命中；</li>
     *   <li>文本含有小节标签关键词（{@link #SUBLABEL_KEYWORDS}，如“描述/设计/画面/要素”）进一步确认。</li>
     * </ol>
     *
     * <p>允许命中的典型样本："2、输入要素描述"、"3、功能描述"、"5、输入要素描述"。
     * 不会误伤的真实标题："总体设计"（无顿号）、"13. 输出要素描述"（点编号）、
     * "3 海易办移动端升级"（空格编号）、任意长描述性章节标题。</p>
     */
    public static boolean isTopLevelShortLabel(XWPFParagraph para) {
        // 1. 必须是顶层（level 1）
        java.util.Optional<Integer> level = HeadingDetector.detectHeadingLevel(para);
        if (level.isEmpty() || level.get() != 1) return false;

        String text = para.getText();
        if (text == null) return false;
        text = text.trim();
        if (text.isEmpty() || text.length() > SHORT_LABEL_MAX_LENGTH) return false;

        // 3. 必须是顿号枚举编号开头（误标标签的硬信号）
        if (!ENUMERATED_LABEL_PREFIX.matcher(text).find()) return false;

        // 4. 含有小节标签关键词，进一步确认是小节标签而非普通编号章节
        for (String kw : SUBLABEL_KEYWORDS) {
            if (text.contains(kw)) return true;
        }
        return false;
    }

    // ==================== 格式化操作 ====================

    /**
     * 清除段落中所有 run 的全部直接格式化（整个 rPr 元素）。
     * 用于真实标题：让标题完全由目标文档的 HeadingN 段落样式控制外观。
     *
     * @return 是否实际清除了至少一个 rPr
     */
    static boolean stripAllRunFormatting(CTP ctp) {
        boolean cleaned = false;
        for (CTR run : ctp.getRList()) {
            if (run.isSetRPr()) {
                run.unsetRPr();
                cleaned = true;
            }
        }
        return cleaned;
    }

    /**
     * 降级伪标题：清除整个 run 的直接格式化（rPr），使其完全继承正文（Normal）样式外观。
     *
     * <p>与真实标题处理一致地移除 rPr，去掉加粗 / 大字号等“标题化”外观；文本本身保留。
     * 对正文视觉而言，清除颜色 / 斜体等属性无负面影响——伪标题本就应是普通正文。
     * 采用整段清除（而非按元素名做 XML 字符串替换）以兼容 POI 的命名空间前缀变化
     * （rPr 片段可能以 main: / w: 等不同前缀序列化，逐前缀正则不可靠）。</p>
     *
     * @return 是否实际清除了至少一个 run 的 rPr
     */
    static boolean demotePseudoHeading(CTP ctp) {
        return stripAllRunFormatting(ctp);
    }
}
