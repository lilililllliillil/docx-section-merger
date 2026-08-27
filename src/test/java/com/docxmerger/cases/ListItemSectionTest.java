package com.docxmerger.cases;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.Test;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 回归测试：深层标题下的“单层数字编号有序列表项”不应被解析为章节节点。
 *
 * <p>对应截图问题：章节 "3.2.1.2.2.16" 下的 "1. 身份证号..." / "2. 联系电话..." 等
 * 实为有序列表项，却被 {@link com.docxmerger.parser.SectionTreeBuilder} 误判为子章节，
 * 出现在导航/目录树中。修复后，这类单层编号列表项归入当前章节正文，不建章节节点。</p>
 *
 * <p>同时验证：顶层平级章节（"1. 章节A"、"2. 章节B"）不受影响，仍正常建为 level1 章节，
 * 避免误伤合法文档结构。</p>
 */
class ListItemSectionTest {

    @Test
    void deepHeadingSingleNumberListItemsAreNotSections() throws Exception {
        XWPFDocument doc = new XWPFDocument();
        // 顶层平级章节（纯文本编号，无样式），放在文档开头，验证不被误伤
        add(doc, "1. 顶层章节A");
        add(doc, "2. 顶层章节B");
        add(doc, "3. 顶层章节C");
        // 真实深层标题（Heading6）：作为顶层章节的子章节，提供层级>=2 的父章节
        XWPFParagraph deep = doc.createParagraph();
        deep.setStyle("Heading6");
        deep.createRun().setText("3.2.1.2.2.16 数据项说明");
        // 其下的单层编号有序列表项（Normal 样式，非真实标题）
        add(doc, "1. 身份证号必须符合国标18位");
        add(doc, "2. 联系电话需为有效手机号");
        add(doc, "3. 邮箱需为有效格式");

        SectionNode root = SectionTreeBuilder.build(doc);

        SectionNode deep16 = findByNumber(root, "3.2.1.2.2.16");
        assertNotNull(deep16, "应解析出 3.2.1.2.2.16 节点");
        assertTrue(deep16.getChildren().isEmpty(),
                "深层标题下的单层编号列表项不应成为子章节，实际子节点: " + childTitles(deep16));

        assertNotNull(findByNumber(root, "1"), "顶层 1. 顶层章节A 应被解析为章节");
        assertNotNull(findByNumber(root, "2"), "顶层 2. 顶层章节B 应被解析为章节");
        assertNotNull(findByNumber(root, "3"), "顶层 3. 顶层章节C 应被解析为章节");
    }

    private static void add(XWPFDocument doc, String text) {
        XWPFParagraph p = doc.createParagraph();
        p.createRun().setText(text);
    }

    private static SectionNode findByNumber(SectionNode n, String num) {
        if (num.equals(n.getSectionNumber())) return n;
        for (SectionNode c : n.getChildren()) {
            SectionNode r = findByNumber(c, num);
            if (r != null) return r;
        }
        return null;
    }

    private static String childTitles(SectionNode n) {
        StringBuilder sb = new StringBuilder();
        for (SectionNode c : n.getChildren()) sb.append(c.getTitle()).append("; ");
        return sb.toString();
    }
}
