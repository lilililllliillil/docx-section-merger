package com.docxmerger.copier;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.*;

/**
 * 样式转移器 - 将源文档中缺失的样式定义复制到目标文档
 *
 * 当源文档的段落/字符使用了自定义样式时，需要将这些样式
 * 定义复制到目标文档，否则拷贝的内容会丢失格式。
 */
public class StyleTransfer {
    private static final Logger LOG = LoggerFactory.getLogger(StyleTransfer.class);

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final Set<String> transferredStyles = new HashSet<>();

    public StyleTransfer(XWPFDocument sourceDoc, XWPFDocument targetDoc) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
    }

    /**
     * 确保拷贝元素中引用的所有样式在目标文档中存在
     *
     * @param copiedElements 已拷贝的 XML 元素列表
     */
    public void ensureStyles(List<XmlObject> copiedElements) {
        // 收集所有引用的样式 ID
        Set<String> referencedStyleIds = new HashSet<>();
        for (XmlObject element : copiedElements) {
            collectStyleIds(element, referencedStyleIds);
        }

        if (referencedStyleIds.isEmpty()) {
            return;
        }

        // 获取目标文档已有的样式
        Set<String> targetStyleIds = getTargetStyleIds();

        // 转移缺失的样式
        for (String styleId : referencedStyleIds) {
            if (!targetStyleIds.contains(styleId) && !transferredStyles.contains(styleId)) {
                transferStyle(styleId);
            }
        }
    }

    /**
     * 收集元素中引用的所有样式 ID（pStyle 和 rStyle）
     */
    private void collectStyleIds(XmlObject element, Set<String> styleIds) {
        String xml = element.xmlText();

        // 匹配 pStyle（段落样式）
        java.util.regex.Pattern pStylePattern = java.util.regex.Pattern.compile(
            "<w:pStyle[^>]*w:val=\"([^\"]+)\"");
        java.util.regex.Matcher pMatcher = pStylePattern.matcher(xml);
        while (pMatcher.find()) {
            styleIds.add(pMatcher.group(1));
        }

        // 匹配 rStyle（字符样式）
        java.util.regex.Pattern rStylePattern = java.util.regex.Pattern.compile(
            "<w:rStyle[^>]*w:val=\"([^\"]+)\"");
        java.util.regex.Matcher rMatcher = rStylePattern.matcher(xml);
        while (rMatcher.find()) {
            styleIds.add(rMatcher.group(1));
        }

        // 匹配 tblStyle（表格样式）
        java.util.regex.Pattern tblStylePattern = java.util.regex.Pattern.compile(
            "<w:tblStyle[^>]*w:val=\"([^\"]+)\"");
        java.util.regex.Matcher tblMatcher = tblStylePattern.matcher(xml);
        while (tblMatcher.find()) {
            styleIds.add(tblMatcher.group(1));
        }
    }

    /**
     * 获取目标文档中已有的样式 ID 集合
     */
    private Set<String> getTargetStyleIds() {
        Set<String> ids = new HashSet<>();
        try {
            CTStyles targetStyles = targetDoc.getStyle();
            if (targetStyles != null) {
                for (CTStyle style : targetStyles.getStyleList()) {
                    ids.add(style.getStyleId());
                }
            }
        } catch (Exception e) {
            LOG.debug("获取目标文档样式列表失败: {}", e.getMessage());
        }
        return ids;
    }

    /**
     * 从源文档转移一个样式定义到目标文档
     */
    private void transferStyle(String styleId) {
        try {
            CTStyles sourceStyles = sourceDoc.getStyle();
            if (sourceStyles == null) {
                LOG.debug("源文档没有样式定义");
                return;
            }

            // 查找源样式定义
            CTStyle sourceStyle = null;
            for (CTStyle style : sourceStyles.getStyleList()) {
                if (styleId.equals(style.getStyleId())) {
                    sourceStyle = style;
                    break;
                }
            }

            if (sourceStyle == null) {
                LOG.debug("源文档中找不到样式: {}", styleId);
                return;
            }

            // 深拷贝样式定义
            CTStyle copiedStyle = (CTStyle) sourceStyle.copy();

            // 获取或创建目标文档的样式定义
            CTStyles targetStyles = targetDoc.getStyle();
            if (targetStyles == null) {
                LOG.warn("目标文档没有样式定义，无法添加样式: {}", styleId);
                return;
            }

            // 检查目标是否已有该样式（避免覆盖）
            for (CTStyle existing : targetStyles.getStyleList()) {
                if (styleId.equals(existing.getStyleId())) {
                    LOG.debug("目标文档已有样式 {}，跳过", styleId);
                    transferredStyles.add(styleId);
                    return;
                }
            }

            // 添加样式
            targetStyles.addNewStyle().set(copiedStyle);
            transferredStyles.add(styleId);
            LOG.debug("样式转移完成: {}", styleId);

            // 递归处理 basedOn（父样式可能也需要转移）
            if (sourceStyle.isSetBasedOn()) {
                String basedOnId = sourceStyle.getBasedOn().getVal();
                Set<String> targetStyleIds = getTargetStyleIds();
                if (!targetStyleIds.contains(basedOnId)) {
                    transferStyle(basedOnId);
                }
            }

        } catch (Exception e) {
            LOG.warn("转移样式 {} 失败: {}", styleId, e.getMessage());
        }
    }
}
