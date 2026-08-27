package com.docxmerger.parser;

import com.docxmerger.model.SectionNode;
import com.docxmerger.normalizer.SourceHeadingNormalizer;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFSDT;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.xmlbeans.XmlCursor;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import java.util.*;

/**
 * 章节树构建器 - 将文档的 body 元素组织成章节树结构
 */
public class SectionTreeBuilder {
    private static final Logger LOG = LoggerFactory.getLogger(SectionTreeBuilder.class);

    /** 构建进度回调：current 为已处理的 body 元素数，total 为总数（估算） */
    @FunctionalInterface
    public interface ProgressCallback {
        void onProgress(int current, int total);
    }

    /**
     * 从 XWPFDocument 构建章节树
     *
     * 算法：
     * 1. 遍历文档所有 body 元素
     * 2. 检测标题段落，确定章节层级
     * 3. 将非标题元素归入当前章节
     * 4. 自动计算章节编号
     */
    /**
     * 从 XWPFDocument 构建章节树。
     *
     * 重要：直接遍历 CTBody 的底层 XML 子节点（w:p / w:t间 / w:sdt …），而不是依赖
     * XWPFDocument.getBodyElements()。后者是构造时缓存的高层列表，在通过 moveXml 插入
     * 元素后不会自动刷新；而 CTBody 的 XML 在 moveXml 之后始终最新。这样在多规则顺序
     * 合并时，每条规则都能看到上一条规则已插入的章节，从而正确计算编号与插入位置，
     * 无需对整篇文档做全量序列化/反序列化（对 200MB 级大文档可避免 OOM 与大量耗时）。
     */
    public static SectionNode build(XWPFDocument doc) {
        return build(doc, null);
    }

    public static SectionNode build(XWPFDocument doc, ProgressCallback cb) {
        SectionNode root = new SectionNode(0, ""); // 前言节点
        CTBody body = doc.getDocument().getBody();

        // 使用栈来维护当前的章节层级
        Deque<SectionNode> stack = new ArrayDeque<>();
        stack.push(root);

        // 记录最近一个“真实标题”（Heading 命名样式或 outlineLvl）的级别，
        // 用于纠正 Normal/正文样式里带数字编号的小标题层级。
        int[] lastRealLevel = { 0 };

        // 若调用方需要进度反馈，先快速统计 body 子元素总数（仅 XML 游标移动，开销很小）
        int total = -1;
        if (cb != null) {
            total = 0;
            XmlCursor countCursor = body.newCursor();
            try {
                if (countCursor.toFirstChild()) {
                    do { total++; } while (countCursor.toNextSibling());
                }
            } finally {
                countCursor.dispose();
            }
        }
        final int totalElements = total;
        int[] current = { 0 };

        XmlCursor cursor = body.newCursor();
        try {
            if (cursor.toFirstChild()) {
                do {
                    QName qName = cursor.getName();
                    if (qName == null) continue;
                    String local = qName.getLocalPart();

                    IBodyElement element;
                    if ("p".equals(local)) {
                        element = new XWPFParagraph((CTP) cursor.getObject(), doc);
                    } else if ("tbl".equals(local)) {
                        element = new XWPFTable((CTTbl) cursor.getObject(), doc);
                    } else if ("sdt".equals(local)) {
                        try {
                            element = new XWPFSDT((CTSdtBlock) cursor.getObject(), doc);
                        } catch (Exception e) {
                            element = null; // 不支持的 SDT 形态：跳过
                        }
                    } else {
                        // sectPr 等非内容元素：跳过（与 getBodyElements() 行为一致）
                        continue;
                    }
                    if (element == null) continue;

                    processElement(element, root, stack, lastRealLevel);

                    current[0]++;
                    if (cb != null) {
                        cb.onProgress(current[0], totalElements);
                    }
                } while (cursor.toNextSibling());
            }
        } finally {
            cursor.dispose();
        }

        return root;
    }

    /** 将单个 body 元素归入章节树（标题则建节点入栈，否则归入当前章节） */
    private static void processElement(IBodyElement element, SectionNode root, Deque<SectionNode> stack,
                                       int[] lastRealLevel) {
        if (element instanceof XWPFParagraph) {
            XWPFParagraph paragraph = (XWPFParagraph) element;
            Optional<Integer> headingLevelOpt = HeadingDetector.detectHeadingLevel(paragraph);

            if (headingLevelOpt.isPresent()) {
                int level = headingLevelOpt.get();

                // 区分“真实标题”（Heading 命名样式 / outlineLvl）和“文本推断标题”
                boolean realHeading = isRealHeading(paragraph);

                // 正文内小标题（如 "1. 输入要素描述"、"输入画面设计"）：以文本编号被推断为标题，
                // 但实际是加粗/大字号的正文段落。不应进入章节树（避免出现在导航目录），
                // 而是作为当前章节的正文元素保留，维持其视觉格式。
                if (!realHeading && SourceHeadingNormalizer.isPseudoHeading(paragraph)) {
                    SectionNode current = stack.peek();
                    current.getDirectBodyElements().add(element);
                    return;
                }

                // 列表项识别（仅作用于“文本编号推断”的非真实标题）：
                // 当段落层级“浅于”其直接嵌套的父章节时（如父章节为 "3.2.1.2.2.16" 层级6，
                // 而本段是单层编号 "1. 身份证号..." 层级1），它不构成父章节的合法子章节
                // （合法子章节层级应为 7+，编号应延续父 "3.2.1.2.2.16.1"），因此极可能是
                // 深层章节下的有序列表项，不应进入章节树/导航目录，归入当前章节正文即可。
                // 顶层/平级章节（level >= 父层级，如文档开头的 "1. 章节A"、"2. 章节B"）不受影响，
                // 仍正常建节点；合法多级编号子章节（level > 父层级）也不会命中此分支。
                if (!realHeading && level < stack.peek().getHeadingLevel()) {
                    SectionNode listParent = stack.peek();
                    listParent.getDirectBodyElements().add(element);
                    return;
                }

                if (realHeading) {
                    lastRealLevel[0] = level;
                } else {
                    // 病理文档常见：正文用 Normal 样式写小标题，如“1. 输入要素描述”。
                    // 若其文本编号级别 <= 前一个真实标题级别，且前面已有真实标题，
                    // 则把它视为前一个真实标题的下一级子标题，避免全部挂到根节点。
                    if (level <= lastRealLevel[0] && lastRealLevel[0] >= 2 && level >= 1) {
                        level = Math.min(lastRealLevel[0] + 1, 9);
                    }
                }

                // 弹出栈，直到找到级别小于当前标题的父节点
                while (stack.size() > 1 && stack.peek().getHeadingLevel() >= level) {
                    stack.pop();
                }

                SectionNode parent = stack.peek();

                // 优先从标题文本中提取已有编号（如 "3.1 服务端" -> "3.1"），
                // 使 sectionNumber 与 Word 中显示的章节号一致，避免重新生成编号造成双重编号。
                // 重要：调用无 level 重载，禁止 normalizeToLevel 对编号做截断。
                // 对于“从源文档复制、层级已被重新调整后”的标题，其文本仍是源文档的深层旧编号
                // （如 "3.1.1.2.1 海易办移动端升级"，实际落在目标文档二层），若按其被重新调整的
                // 层级(2)截断为 "3.1" 会与目标文档真实的 "3.1 总体框架设计" 撞号，导致
                // findByNumber("3.1") 命中错误的（插入的）节点、插入位置算错。
                // 不截断则保留完整旧编号（唯一、不撞号），最终由 HeadingRenumberer 统一重写文本编号。
                String rawText = paragraph.getText().trim();
                String number = generateSectionNumber(parent);
                String cleanTitle = rawText;
                String[] extracted = HeadingDetector.extractNumberPrefix(rawText);
                if (extracted != null && !extracted[1].isEmpty()) {
                    number = extracted[0];
                    cleanTitle = extracted[1];
                }

                // 创建章节节点
                SectionNode node = new SectionNode(level, number);
                node.setHeadingParagraph(paragraph);
                node.setTitle(cleanTitle);
                parent.addChild(node);

                stack.push(node);
                LOG.debug("发现标题: {} {}", number, paragraph.getText());
                return;
            }
        }

        // 非标题元素：归入当前栈顶章节
        SectionNode current = stack.peek();
        current.getDirectBodyElements().add(element);
    }

    /** 复用 HeadingDetector 的真实标题判断（含样式名兜底） */
    private static boolean isRealHeading(XWPFParagraph paragraph) {
        return HeadingDetector.isRealHeading(paragraph);
    }

    /** 基于父节点的子节点数量生成章节编号 */
    private static String generateSectionNumber(SectionNode parent) {
        int count = parent.getChildren().size() + 1;
        String parentNumber = parent.getSectionNumber();
        if (parentNumber.isEmpty()) {
            return String.valueOf(count);
        }
        return parentNumber + "." + count;
    }

    /**
     * 打印文档的章节结构
     */
    public static void printTree(XWPFDocument doc) {
        SectionNode root = build(doc);
        System.out.println("文档章节结构:");
        System.out.println("============");
        System.out.println(root.toTreeString(0));
    }
}
