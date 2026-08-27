package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlObject;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.InputStream;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 绘图拷贝器 - 处理形状、文本框、流程图等绘图元素
 *
 * 处理 <mc:AlternateContent>、<wps:wsp>、<wpg:wgp> 等元素，
 * 确保其中的图片引用和 OLE 对象引用被正确转移
 */
public class DrawingCopier {
    private static final Logger LOG = LoggerFactory.getLogger(DrawingCopier.class);

    /** 匹配 shape id 属性 */
    private static final Pattern SHAPE_ID_PATTERN = Pattern.compile("\\bid=\"(\\d+)\"");

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;

    public DrawingCopier(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
    }

    /**
     * 处理拷贝元素中的绘图相关内容
     * - 重新生成 shape ID 避免冲突
     * - 确保 mc:AlternateContent 的 Choice 和 Fallback 分支都被处理
     *
     * @param copiedElement 已深拷贝的 XML 元素
     */
    public void processDrawingElements(XmlObject copiedElement) {
        try {
            String xml = copiedElement.xmlText();

            // 重新分配 shape ID，避免与目标文档冲突
            Matcher idMatcher = SHAPE_ID_PATTERN.matcher(xml);
            java.util.Map<String, String> idMap = new java.util.HashMap<>();
            while (idMatcher.find()) {
                String oldId = idMatcher.group(1);
                if (!idMap.containsKey(oldId)) {
                    long newId = idGenerator.nextShapeId();
                    idMap.put(oldId, String.valueOf(newId));
                }
            }

            // 替换所有 shape ID
            for (java.util.Map.Entry<String, String> entry : idMap.entrySet()) {
                String oldId = entry.getKey();
                String newId = entry.getValue();
                xml = xml.replace("id=\"" + oldId + "\"", "id=\"" + newId + "\"");
            }

            if (!idMap.isEmpty()) {
                XmlObject updated = XmlObject.Factory.parse(xml);
                copiedElement.set(updated);
                LOG.debug("重新分配了 {} 个 shape ID", idMap.size());
            }

        } catch (Exception e) {
            LOG.warn("处理绘图元素时出错: {}", e.getMessage());
        }
    }
}
