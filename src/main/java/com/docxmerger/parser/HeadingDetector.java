package com.docxmerger.parser;

import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.Arrays;
import java.util.Optional;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 标题检测器 - 识别段落是否为标题及其级别
 *
 * 检测策略（按优先级）：
 * 1. 真实 Word 标题样式：paragraph.getStyle() 匹配 Heading1~Heading9 或中文“标题N”。
 *    一旦命中即采用——标准样式文档及合并后写入的 HeadingN 样式均走此路，行为不变。
 * 2. 大纲级别：outlineLvl 属性。合并/规范化后的标题文本仍带源旧编号，易被文本模式误判，
 *    而 outlineLvl 由写入方精确设置，故优先于文本编号；未设置时落到策略3。
 * 3. 文本编号模式：段落文字匹配 "1.1. "/"2.1.1. "/"第三章 " 时，以其编号段数作为层级。
 *    用于“扁平样式 + 文字多级编号”型文档（样式/大纲无法表达真实层级）。
 * 4. 样式继承链：basedOn 指向 HeadingN 的自定义样式。
 */
public class HeadingDetector {
    private static final Logger LOG = LoggerFactory.getLogger(HeadingDetector.class);

    /** 匹配 "Heading1"~"Heading9"，也支持带空格 */
    private static final Pattern HEADING_STYLE_PATTERN = Pattern.compile(
        "(?i)(?:heading)\\s*(\\d)"
    );

    /** 匹配中文数字章节，如 "第一章 " */
    private static final Pattern CHINESE_CHAPTER_PATTERN = Pattern.compile(
        "^第[一二三四五六七八九十]+章\\s+"
    );

    /** 匹配数字编号章节，如 "1.1. ", "2.1.1. ", "3.4.1.1. " */
    private static final Pattern NUMBERED_SECTION_PATTERN = Pattern.compile(
        "^(\\d+(?:\\.\\d+)*)\\.\\s+"
    );

    /** 从标题文本提取前导编号（支持 "3 标题" / "3.1 标题" / "3.1. 标题" / "1. 输入要素描述"）。 */
    private static final Pattern NUMBER_PREFIX_PATTERN = Pattern.compile(
        "^(\\d+(?:\\.\\d+)*)\\.?\\s+(.*)$"
    );

    /** 松散提取：编号与标题直接相连，或编号内部含空白（如 "3.1.1.1功能列表" / "3.1.1.2 .2智能客服"）。 */
    private static final Pattern NUMBER_PREFIX_LOOSE_PATTERN = Pattern.compile(
        "^(\\d[\\d\\.\\s]*\\d)(.*)$"
    );

    /**
     * 检测段落是否为标题，返回标题级别（1-9），非标题返回 empty
     */
    public static Optional<Integer> detectHeadingLevel(XWPFParagraph paragraph) {
        String styleId = paragraph.getStyle();
        String text = paragraph.getText().trim();

        // 空文本段落不可能是真实标题（多为目录/分隔符等排版残留，例如 4.docx 目录区
        // 末尾那段 style=toc2 但无文字的空段落），直接排除，避免生成空章节节点。
        if (text.isEmpty()) {
            return Optional.empty();
        }

        // 快速排除：如果样式明确是正文，直接返回 empty
        if (styleId != null && !styleId.isEmpty()) {
            String lower = styleId.toLowerCase();
            if (lower.equals("normal") || lower.equals("正文") || lower.equals("body text") || lower.equals("body")) {
                return Optional.empty();
            }
            // 排除“目录”专有样式（Word 自动目录字段样式名），但保留“table of contents”黑名单
            if (lower.contains("table of contents")) {
                return Optional.empty();
            }
        }

        // 策略2（优先于样式名）：大纲级别（outlineLvl）。
        //   outlineLvl 由 ElementCopier.adjustHeadingLevel / DocxNormalizer 精确设置，
        //   是“层级的最可信信号”。合并/规范化后的标题文本仍保留源旧编号（如 "3.3.1."），
        //   且源文档的样式经 StyleNumberingTransfer 转移到目标文档后，其样式名可能在目标
        //   文档中被误识别为另一层级（例如源样式 "9" 落到目标样式 "5"，而 "5" 在目标中是
        //   level-3 标题）——若按“样式名”判定会系统性地错判层级。故此处【先于样式名】采用
        //   outlineLvl，从而正确还原 变子/同级 合并后的真实层级。
        //   对标准 Word 文档，HeadingN 样式与其 outlineLvl 天然一致，此调整不改变其行为；
        //   仅当“样式名”与“显式 outlineLvl”冲突时才以 outlineLvl 为准。
        Optional<Integer> outlineLevel = detectByOutlineLevel(paragraph);
        if (outlineLevel.isPresent()) {
            return outlineLevel;
        }

        // 排除真正的目录条目（TOC 字段码 / 点前导符 / 尾随页码）。
        // 必须在“标题样式名”判定之前排除——否则“toc N”样式的手动目录条目会被
        // matchHeadingStyle 误判为真实标题、建出错误章节树节点，导致 findByNumber
        // 命中错误位置、章节数暴涨。但显式 outlineLvl 的段落已在上一步直接返回，不受影响。
        if (isTocEntry(paragraph, text)) {
            return Optional.empty();
        }

        // 策略1：真实 Word 标题样式（Heading1~Heading9 命名样式，或中文“标题N”）。
        //   未设置 outlineLvl（或 outlineLvl 未命中）时，作为权威信号采用，不再参考文本编号，
        //   以保证标准样式文档（及合并后由 ElementCopier 写入的 HeadingN 样式）行为完全不变。
        if (styleId != null && !styleId.isEmpty()) {
            Optional<Integer> realLevel = matchHeadingStyle(styleId);
            if (realLevel.isPresent()) {
                return realLevel;
            }
            // 有些文档样式 ID 是数字（如 "1"），但样式名是 "heading 1"，
            // 此时用样式名再匹配一次。
            String styleName = getStyleName(paragraph, styleId);
            if (styleName != null && !styleName.isEmpty()) {
                realLevel = matchHeadingStyle(styleName);
                if (realLevel.isPresent()) {
                    return realLevel;
                }
            }
        }

        // 策略3：文本编号模式（扁平样式文档的权威信号）。
        //   当文档未使用标准 Heading 命名样式且未设置 outlineLvl（例如原始 3/4.docx
        //   套用纯数字样式 ID、无 outlineLvl）时，章节层级仅靠文字里的
        //   “1.1.”“2.1.1.”“3.4.1.4.” 体现，此时以文本编号推导层级。
        Optional<Integer> textLevel = detectByTextPattern(paragraph);
        if (textLevel.isPresent()) {
            return textLevel;
        }

        // 策略4：样式继承链（basedOn 指向 HeadingN 的自定义样式）。
        if (styleId != null && !styleId.isEmpty()) {
            Optional<Integer> inheritedLevel = detectByStyleInheritance(paragraph, styleId);
            if (inheritedLevel.isPresent()) {
                return inheritedLevel;
            }
        }

        return Optional.empty();
    }

    /** 根据样式 ID 从文档样式定义中取出样式名（如 id="1" -> "heading 1"） */
    private static String getStyleName(XWPFParagraph paragraph, String styleId) {
        try {
            var styles = paragraph.getDocument().getStyle();
            if (styles == null) return null;
            for (var style : styles.getStyleList()) {
                if (styleId.equals(style.getStyleId()) && style.isSetName()) {
                    return style.getName().getVal();
                }
            }
        } catch (Exception e) {
            LOG.debug("获取样式名时出错: {}", e.getMessage());
        }
        return null;
    }

    /**
     * 判断段落是否为“真实标题”：使用 Heading 命名样式（或中文“标题N”）、
     * 显式 outlineLvl（且小于 9，9 表示“正文文本”覆盖）。
     */
    public static boolean isRealHeading(XWPFParagraph paragraph) {
        try {
            CTP ctp = paragraph.getCTP();
            if (ctp != null && ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
                long val = ctp.getPPr().getOutlineLvl().getVal().longValue();
                // outlineLvl=9 在 Word 中表示“正文文本”，用于让标题样式段落不出现在目录/导航中
                if (val >= 9) {
                    return false;
                }
                // 显式 outlineLvl（0-8）即真实标题
                return true;
            }

            String styleId = paragraph.getStyle();
            if (styleId != null && !styleId.isEmpty()) {
                if (matchHeadingStyle(styleId).isPresent()) {
                    return true;
                }
                String styleName = getStyleName(paragraph, styleId);
                if (styleName != null && matchHeadingStyle(styleName).isPresent()) {
                    return true;
                }
            }
        } catch (Exception ignored) {
        }
        return false;
    }

    /**
     * 通过样式ID匹配“真实 Word 标题样式”的级别。
     * 仅识别命名化的标题样式：
     *   - "Heading1"~"Heading9"（含 "heading 2" 等带空格写法）
     *   - 中文 "标题1"~"标题9"
     * 注意：不再把任意纯数字样式 ID（如 "2"、"15"、"23"）当作层级——
     * 这类数字 ID 在扁平样式文档中与真实层级无关（它们只是样式编号），
     * 若据此推断层级会把正文/章节全部判错。扁平文档的层级改由文本编号（策略2）推导。
     */
    public static Optional<Integer> matchHeadingStyle(String styleId) {
        // 匹配 "Heading1" ~ "Heading9", "heading 1" ~ "heading 9"
        Matcher matcher = HEADING_STYLE_PATTERN.matcher(styleId);
        if (matcher.matches()) {
            int level = Integer.parseInt(matcher.group(1));
            if (level >= 1 && level <= 9) {
                return Optional.of(level);
            }
        }

        // 匹配中文样式名 "标题1" ~ "标题9"
        if (styleId.contains("标题")) {
            try {
                String digits = styleId.replaceAll("[^\\d]", "");
                if (!digits.isEmpty()) {
                    int level = Integer.parseInt(digits);
                    if (level >= 1 && level <= 9) {
                        return Optional.of(level);
                    }
                }
            } catch (NumberFormatException ignored) {}
        }

        // 匹配 "toc 1"~"toc 9" / "TOC 1" / "目录 1"（某些中文模板把 toc N 当作真实标题样式）
        Matcher tocM = Pattern.compile("(?:toc|目录)\\s*(\\d)").matcher(styleId.toLowerCase());
        if (tocM.find()) {
            int level = Integer.parseInt(tocM.group(1));
            if (level >= 1 && level <= 9) {
                return Optional.of(level);
            }
        }

        return Optional.empty();
    }

    /**
     * 通过 outlineLvl 属性检测标题级别
     * outlineLvl=0 对应 Heading1, outlineLvl=8 对应 Heading9。
     * outlineLvl>=9 在 Word 中表示“正文文本”（即使段落样式是 HeadingN），
     * 用于让标题样式段落不出现在目录/导航中，此处按非标题处理。
     */
    private static Optional<Integer> detectByOutlineLevel(XWPFParagraph paragraph) {
        try {
            CTP ctp = paragraph.getCTP();
            if (ctp != null && ctp.isSetPPr()) {
                CTPPr ppr = ctp.getPPr();
                if (ppr.isSetOutlineLvl()) {
                    CTDecimalNumber outlineLvl = ppr.getOutlineLvl();
                    long val = outlineLvl.getVal().longValue();
                    // Word 中 outlineLvl=9 表示“正文文本”，不是标题
                    if (val >= 9) {
                        return Optional.empty();
                    }
                    int level = (int) val + 1;
                    if (level >= 1 && level <= 9) {
                        return Optional.of(level);
                    }
                }
            }
        } catch (Exception e) {
            LOG.debug("检查 outlineLvl 时出错: {}", e.getMessage());
        }
        return Optional.empty();
    }

    /** 标题最大长度（字符数），超过此长度不通过文本模式识别为标题 */
    private static final int HEADING_MAX_LENGTH = 120;

    /**
     * 通过文本内容模式识别标题级别
     * 适用于文档未使用标准 Heading 样式的情况
     */
    private static Optional<Integer> detectByTextPattern(XWPFParagraph paragraph) {
        try {
            String text = paragraph.getText().trim();
            if (text.isEmpty()) {
                return Optional.empty();
            }

            // 标题通常较短，超过最大长度则直接排除
            if (text.length() > HEADING_MAX_LENGTH) {
                return Optional.empty();
            }

            // 检查段落的run属性，如果包含目录特有的标记（如制表符后的页码），则跳过
            // 目录条目通常包含制表符和页码数字
            if (isTocEntry(paragraph, text)) {
                return Optional.empty();
            }

            // 策略4a：匹配中文章节，如 "第一章 引言"
            if (CHINESE_CHAPTER_PATTERN.matcher(text).find()) {
                return Optional.of(1);
            }

            // 策略4b：匹配数字编号，如 "1.1. 编写目的", "2.1.1. 项目背景"
            Matcher matcher = NUMBERED_SECTION_PATTERN.matcher(text);
            if (matcher.find()) {
                String numberPart = matcher.group(1);
                // 计算层级：1.1. -> 2级, 2.1.1. -> 3级
                String[] parts = numberPart.split("\\.");
                int level = parts.length;
                if (level >= 1 && level <= 9) {
                    return Optional.of(level);
                }
            }

        } catch (Exception e) {
            LOG.debug("检查文本模式时出错: {}", e.getMessage());
        }
        return Optional.empty();
    }

    /**
     * 检查段落是否为目录条目。
     * 目录条目格式多样：带制表符页码、点前导符、页码前缀/后缀等。
     * 大文件常见“页码前缀”格式："246 3. 输出要素描述"（页码+章节号+标题）。
     */
    private static boolean isTocEntry(XWPFParagraph paragraph, String text) {
        try {
            if (text == null || text.isEmpty()) {
                return false;
            }

            // 1. 段落样式：TOC 样式直接判定为目录条目
            String styleId = paragraph.getStyle();
            if (styleId != null) {
                String lower = styleId.toLowerCase();
                if (lower.startsWith("toc") || lower.contains("table of contents")) {
                    return true;
                }
            }

            // 2. 底层 XML 字段：若包含 TOC / HYPERLINK _Toc / PAGEREF 字段，直接判定
            if (hasTocField(paragraph)) {
                return true;
            }

            String trimmed = text.trim();

            // 3. 点前导符目录（"2.2. 项目建设内容..........8"）
            if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+?\\.{3,}\\d+$")) {
                return true;
            }

            // 4. 页码前缀目录（大文件常见）："246 3. 输出要素描述"
            //    页码（数字）+ 空白 + 章节编号 + 标题。同时要求标题较短，避免误伤正文。
            if (trimmed.matches("^\\d+[\\s\\t]+\\d+(?:\\.\\d+)*\\.\\s+.+$") && trimmed.length() <= 120) {
                return true;
            }

            // 5. 传统目录：章节编号+标题+制表符/空白+页码
            if (trimmed.contains("\t")) {
                String[] parts = trimmed.split("\t");
                if (parts.length >= 2) {
                    String lastPart = parts[parts.length - 1].trim();
                    if (lastPart.matches("\\d+")) {
                        return true;
                    }
                }
            }
            if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+[\\s\\t]+\\d+$")) {
                return true;
            }

            // 6. 中文章目录（"第一章 引言\t4" 或 "第一章 引言..........4"）
            if (trimmed.length() <= 60 && CHINESE_CHAPTER_PATTERN.matcher(trimmed).find()) {
                // 末尾或制表符后是数字页码
                if (trimmed.matches("^.+[\\s\\t]+\\d+$") || trimmed.matches("^.+\\.{3,}\\d+$")) {
                    return true;
                }
            }

            // 7. 单独的“目录”标题（含“目 录”这种加空格规避匹配的变体）
            if (trimmed.replaceAll("\\s+", "").equals("目录")
                    || trimmed.startsWith("目录\t")) {
                return true;
            }

            // 8. 无分隔符尾随页码的手动目录条目（中文模板常见）：
            //    "3.1. 设计原则63"、"2.1.1. 项目背景8" —— 编号 + 标题 + 直接相连的页码数字；
            //    "第一章 引言4"、"第二章 任务综述5" —— 中文章节名 + 直接相连的页码数字。
            //    真实章节标题不会以纯数字页码结尾（如 "3.1. 设计原则"），故借此区分。
            if (trimmed.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+\\d{1,4}$")
                    || trimmed.matches("^第[一二三四五六七八九十百零]+章\\s+.+\\d{1,4}$")) {
                return true;
            }

        } catch (Exception e) {
            LOG.debug("检查目录条目时出错: {}", e.getMessage());
        }
        return false;
    }

    /**
     * 检查段落底层 XML 是否包含目录相关字段（TOC、HYPERLINK _Toc、PAGEREF）。
     * 更新域后字段可能已断开，但作为辅助信号很可靠。
     */
    private static boolean hasTocField(XWPFParagraph paragraph) {
        try {
            CTP ctp = paragraph.getCTP();
            if (ctp == null) return false;
            for (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTR run : ctp.getRList()) {
                if (run.sizeOfFldCharArray() > 0) {
                    return true; // 任意字段字符（Word 目录条目含 fldChar）
                }
                if (run.sizeOfInstrTextArray() > 0) {
                    for (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTText instr : run.getInstrTextList()) {
                        String t = instr.getStringValue();
                        if (t != null) {
                            String low = t.toLowerCase();
                            if (low.contains("toc") || low.contains("pageref") || low.contains("_toc")) {
                                return true;
                            }
                        }
                    }
                }
            }
        } catch (Exception e) {
            LOG.debug("检查 TOC 字段时出错: {}", e.getMessage());
        }
        return false;
    }

    /**
     * 从标题文本中提取前导数字编号，如 "3.1 服务端" -> ["3.1", "服务端"]。
     * 支持格式："3 标题" / "3.1 标题" / "3.1. 标题" / "1. 输入要素描述"。
     * 若文本不以数字编号开头，则返回 null。
     */
    public static String[] extractNumberPrefix(String text) {
        return extractNumberPrefix(text, -1);
    }

    /**
     * 从标题文本中提取前导数字编号，并按 expectedLevel 校准层级。
     * 额外支持松散格式："3.1.1.1功能列表"、"3.1.1.2 .2智能客服"（编号内部或前后含空白）。
     */
    public static String[] extractNumberPrefix(String text, int expectedLevel) {
        if (text == null) {
            return null;
        }
        String trimmed = text.trim();

        // 预处理：去掉编号段内部的空白，如 "3.1.1.2 .2智能客服" -> "3.1.1.2.2智能客服"
        trimmed = trimmed.replaceAll("(?<=\\d)\\s+(?=\\.)|(?<=\\.)\\s+(?=\\d)", "");

        // 1. 严格模式：编号后有明确分隔符
        Matcher matcher = NUMBER_PREFIX_PATTERN.matcher(trimmed);
        if (matcher.find()) {
            return normalizeToLevel(new String[] { matcher.group(1), matcher.group(2).trim() }, expectedLevel);
        }

        // 2. 松散模式：编号与标题直接相连
        Matcher loose = NUMBER_PREFIX_LOOSE_PATTERN.matcher(trimmed);
        if (loose.find()) {
            String rawNumber = loose.group(1).trim().replaceAll("\\s+", "");
            String title = loose.group(2).trim();
            if (!title.isEmpty()) {
                return normalizeToLevel(new String[] { rawNumber, title }, expectedLevel);
            }
        }

        return null;
    }

    /** 把提取的编号校准到 expectedLevel；若 expectedLevel<=0 则原样返回。 */
    private static String[] normalizeToLevel(String[] pair, int expectedLevel) {
        if (expectedLevel <= 0) {
            return pair;
        }
        String number = pair[0];
        String title = pair[1];
        String[] parts = number.split("\\.");
        int actual = parts.length;
        if (actual == expectedLevel) {
            return pair;
        }
        if (actual > expectedLevel) {
            // 截断到 expectedLevel，被截断部分放回 title
            String adjusted = String.join(".", Arrays.copyOfRange(parts, 0, expectedLevel));
            String dropped = String.join(".", Arrays.copyOfRange(parts, expectedLevel, actual));
            String newTitle = (dropped + " " + title).trim();
            return new String[] { adjusted, newTitle };
        }
        // actual < expectedLevel：无法可靠扩展，保留原编号
        return pair;
    }

    /**
     * 通过样式继承链检测标题级别
     */
    private static Optional<Integer> detectByStyleInheritance(XWPFParagraph paragraph, String styleId) {
        try {
            org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles styles =
                paragraph.getDocument().getStyle();
            if (styles != null) {
                for (org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle style : styles.getStyleList()) {
                    if (styleId.equals(style.getStyleId())) {
                        if (style.isSetBasedOn()) {
                            String basedOnId = style.getBasedOn().getVal();
                            return matchHeadingStyle(basedOnId);
                        }
                        break;
                    }
                }
            }
        } catch (Exception e) {
            LOG.debug("检查样式继承时出错: {}", e.getMessage());
        }
        return Optional.empty();
    }
}
