package com.docxmerger.extractor;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.List;

/**
 * 章节提取器 - 从文档中提取指定章节的全部元素
 */
public class SectionExtractor {
    private static final Logger LOG = LoggerFactory.getLogger(SectionExtractor.class);

    /**
     * 从章节树中按编号提取章节节点
     */
    public static SectionNode extractNode(SectionNode root, String sectionNumber) {
        SectionNode node = root.findByNumber(sectionNumber);
        if (node == null) {
            throw new SectionNotFoundException(
                "在文档中找不到章节 " + sectionNumber + "\n文档章节结构:\n" + root.toTreeString(0));
        }
        return node;
    }

    /**
     * 从文档中提取指定章节的全部 body 元素（包括标题段落和所有子孙内容）
     */
    public static List<IBodyElement> extractElements(XWPFDocument doc, String sectionNumber) {
        SectionNode root = SectionTreeBuilder.build(doc);
        SectionNode node = extractNode(root, sectionNumber);
        List<IBodyElement> elements = node.getAllElements();
        LOG.info("提取章节 {} 共 {} 个元素", sectionNumber, elements.size());
        return elements;
    }

    /**
     * 从已有的章节树中提取元素
     */
    public static List<IBodyElement> extractFromTree(SectionNode root, String sectionNumber) {
        SectionNode node = extractNode(root, sectionNumber);
        return node.getAllElements();
    }

    /** 自定义异常：章节未找到 */
    public static class SectionNotFoundException extends RuntimeException {
        public SectionNotFoundException(String message) {
            super(message);
        }
    }
}
