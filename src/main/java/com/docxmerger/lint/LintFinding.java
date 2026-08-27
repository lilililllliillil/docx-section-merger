package com.docxmerger.lint;

import org.apache.poi.xwpf.usermodel.XWPFParagraph;

/**
 * 预检发现项：描述一个疑似"层级错乱的不规范标题"。
 *
 * <p>典型场景（也是本次 2.docx 合并"章节膨胀"的根因）：源文档用 {@code Heading1}(outlineLvl=0)
 * 标注嵌套在深层章节内的正文约束说明（如 "4. 身份证号必须符合18位身份证格式校验"），
 * 合并到目标文档后被提升为顶层大纲条目，造成章节数凭空增多。</p>
 */
public class LintFinding {

    /** 严重程度：INFO=提示，WARNING=建议先规范化，ERROR=会破坏合并结果 */
    public enum Severity { INFO, WARNING, ERROR }

    /** 不规范类型 */
    public enum Type {
        /** 正文被误标为较浅层级的真实标题（嵌套深度远大于声明层级），合并后会泄漏为顶层章节 */
        MISLABELED_BODY_HEADING,
        /** 真实标题样式但缺少 outlineLvl，不会出现在导航/目录中（信息性，可能符合预期） */
        HEADING_WITHOUT_OUTLINE
    }

    public final Severity severity;
    public final Type type;
    public final int paragraphIndex;
    public final int declaredLevel;
    public final int nestingDepth;
    public final String text;
    /** 命中的段落对象，供 {@link DocxLinter#normalize} 回写规范化结果（仅内存使用，不序列化） */
    public final XWPFParagraph paragraph;

    public LintFinding(Severity severity, Type type, int paragraphIndex,
                       int declaredLevel, int nestingDepth, String text, XWPFParagraph paragraph) {
        this.severity = severity;
        this.type = type;
        this.paragraphIndex = paragraphIndex;
        this.declaredLevel = declaredLevel;
        this.nestingDepth = nestingDepth;
        this.text = text;
        this.paragraph = paragraph;
    }

    @Override
    public String toString() {
        String t = (text == null) ? "" : (text.length() > 60 ? text.substring(0, 60) + "…" : text);
        return String.format("[%s] %s @段落#%d 声明层级=%d 实际嵌套深度=%d: %s",
                severity, type, paragraphIndex, declaredLevel, nestingDepth, t);
    }
}
