package com.docxmerger.util;

import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * XML DOM 操作工具 - 深拷贝、关系ID扫描/替换、body元素插入
 */
public final class XmlUtils {
    private static final Logger LOG = LoggerFactory.getLogger(XmlUtils.class);

    /** 匹配 rId 格式的正则 */
    private static final Pattern RID_PATTERN = Pattern.compile("rId\\d+");

    private XmlUtils() {}

    /** 深拷贝 XmlObject */
    public static XmlObject deepCopy(XmlObject src) {
        return src.copy();
    }

    /**
     * 扫描 XML 元素中所有的关系引用 ID (r:embed, r:id, r:link)
     * 返回所有找到的 rId 值（去重）
     */
    public static Set<String> findRelationshipIds(XmlObject element) {
        Set<String> rIds = new LinkedHashSet<>();
        String xml = element.xmlText();
        Matcher matcher = RID_PATTERN.matcher(xml);
        while (matcher.find()) {
            rIds.add(matcher.group());
        }
        return rIds;
    }

    /**
     * 替换 XML 中的关系引用 ID
     */
    public static void replaceRelationshipId(XmlObject element, String oldId, String newId) {
        String xml = element.xmlText();
        String replaced = xml.replace("\"" + oldId + "\"", "\"" + newId + "\"");
        if (!replaced.equals(xml)) {
            try {
                XmlObject newObj = XmlObject.Factory.parse(replaced);
                element.set(newObj);
            } catch (Exception e) {
                LOG.warn("替换关系ID失败: {} -> {}: {}", oldId, newId, e.getMessage());
            }
        }
    }

    /**
     * 获取 body 中所有直接子元素的数量
     * 使用 XmlCursor 导航
     */
    public static int getBodyChildCount(CTBody body) {
        int count = 0;
        XmlCursor cursor = body.newCursor();
        try {
            if (cursor.toFirstChild()) {
                count = 1;
                while (cursor.toNextSibling()) {
                    count++;
                }
            }
        } finally {
            cursor.dispose();
        }
        return count;
    }

    /**
     * 在 body 的指定索引位置插入元素（使用 XmlCursor）
     * index=0 表示在第一个子元素之前插入
     * index>=childCount 表示在最后一个子元素之后插入
     */
    public static void insertElementAt(CTBody body, XmlObject element, int index) {
        XmlCursor cursor = body.newCursor();
        XmlCursor srcCursor = null;
        try {
            int childCount = getBodyChildCount(body);

            if (childCount == 0) {
                // body 无子元素，移到 body 元素内部末尾
                cursor.toEndToken();
                srcCursor = element.newCursor();
                srcCursor.copyXml(cursor);
            } else if (index >= childCount) {
                // 插入到最后一个子元素之后
                cursor.toFirstChild();
                for (int i = 1; i < childCount; i++) {
                    cursor.toNextSibling();
                }
                cursor.toEndToken();
                cursor.toNextToken();
                srcCursor = element.newCursor();
                srcCursor.copyXml(cursor);
            } else {
                // 在第 index 个子元素之前插入
                cursor.toFirstChild();
                for (int i = 0; i < index; i++) {
                    cursor.toNextSibling();
                }
                srcCursor = element.newCursor();
                srcCursor.copyXml(cursor);
            }
        } finally {
            cursor.dispose();
            if (srcCursor != null) srcCursor.dispose();
        }
    }

    /**
     * 从 body 中移除指定索引的子元素
     */
    public static void removeElementAt(CTBody body, int index) {
        XmlCursor cursor = body.newCursor();
        try {
            if (!cursor.toFirstChild()) return;
            for (int i = 0; i < index; i++) {
                if (!cursor.toNextSibling()) return;
            }
            cursor.removeXml();
        } finally {
            cursor.dispose();
        }
    }
}
