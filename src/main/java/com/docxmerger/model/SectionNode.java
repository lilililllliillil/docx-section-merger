package com.docxmerger.model;

import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

import java.util.ArrayList;
import java.util.List;

/**
 * 章节树节点 - 表示文档中的一个章节（标题 + 内容）
 */
public class SectionNode {
    /** 章节编号，如 "1", "1.1", "1.1.2" */
    private String sectionNumber;
    /** 标题级别：0=前言（第一个标题前的内容），1=Heading1，2=Heading2 ... */
    private int headingLevel;
    /** 标题段落（前言节点为null） */
    private XWPFParagraph headingParagraph;
    /** 标题文本（去掉前导编号后的纯净标题；null 表示未设置，仍用段落原文） */
    private String title;
    /** 该章节的直接内容元素（段落、表格等，不含子章节的内容） */
    private final List<IBodyElement> directBodyElements = new ArrayList<>();
    /** 子章节列表 */
    private final List<SectionNode> children = new ArrayList<>();
    /** 父节点 */
    private SectionNode parent;
    /** 在文档body元素列表中的起始索引 */
    private int startIndex = -1;
    /** 在文档body元素列表中的结束索引 */
    private int endIndex = -1;

    public SectionNode() {}

    public SectionNode(int headingLevel, String sectionNumber) {
        this.headingLevel = headingLevel;
        this.sectionNumber = sectionNumber;
    }

    public String getSectionNumber() { return sectionNumber; }
    public void setSectionNumber(String sectionNumber) { this.sectionNumber = sectionNumber; }

    public int getHeadingLevel() { return headingLevel; }
    public void setHeadingLevel(int headingLevel) { this.headingLevel = headingLevel; }

    public XWPFParagraph getHeadingParagraph() { return headingParagraph; }
    public void setHeadingParagraph(XWPFParagraph headingParagraph) { this.headingParagraph = headingParagraph; }

    public String getTitle() { return title; }
    public void setTitle(String title) { this.title = title; }

    public List<IBodyElement> getDirectBodyElements() { return directBodyElements; }
    public List<SectionNode> getChildren() { return children; }

    public SectionNode getParent() { return parent; }
    public void setParent(SectionNode parent) { this.parent = parent; }

    public int getStartIndex() { return startIndex; }
    public void setStartIndex(int startIndex) { this.startIndex = startIndex; }

    public int getEndIndex() { return endIndex; }
    public void setEndIndex(int endIndex) { this.endIndex = endIndex; }

    public void addChild(SectionNode child) {
        child.setParent(this);
        children.add(child);
    }

    /** 获取标题文本（优先返回去掉前导编号后的纯净标题） */
    public String getHeadingText() {
        if (title != null) {
            return title;
        }
        return headingParagraph != null ? headingParagraph.getText() : "";
    }

    /**
     * 递归获取该节点及所有子孙节点的全部body元素（按文档顺序）
     */
    public List<IBodyElement> getAllElements() {
        List<IBodyElement> result = new ArrayList<>();
        if (headingParagraph != null) {
            result.add(headingParagraph);
        }
        result.addAll(directBodyElements);
        for (SectionNode child : children) {
            result.addAll(child.getAllElements());
        }
        return result;
    }

    /**
     * 按章节号查找节点
     */
    public SectionNode findByNumber(String number) {
        if (number.equals(this.sectionNumber)) {
            return this;
        }
        for (SectionNode child : children) {
            SectionNode found = child.findByNumber(number);
            if (found != null) {
                return found;
            }
        }
        return null;
    }

    /**
     * 打印章节树
     */
    public String toTreeString(int indent) {
        StringBuilder sb = new StringBuilder();
        String indentStr = repeat("  ", indent);
        if (headingLevel > 0) {
            sb.append(indentStr);
            sb.append(sectionNumber).append(" ").append(getHeadingText());
            sb.append(" [level=").append(headingLevel)
              .append(", elements=").append(directBodyElements.size())
              .append(", children=").append(children.size())
              .append("]");
            sb.append("\n");
        } else {
            sb.append(indentStr);
            sb.append("[前言] elements=").append(directBodyElements.size())
              .append(", children=").append(children.size());
            sb.append("\n");
        }
        for (SectionNode child : children) {
            sb.append(child.toTreeString(indent + 1));
        }
        return sb.toString();
    }

    /** Java 11 兼容的字符串重复 */
    private static String repeat(String s, int count) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < count; i++) {
            sb.append(s);
        }
        return sb.toString();
    }
}
