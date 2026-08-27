package com.docxmerger.copier;

import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFNumbering;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.InputStream;
import java.math.BigInteger;
import java.util.*;

/**
 * 列表编号定义转移器 - 处理源文档中的编号列表（numPr）定义
 *
 * 当源文档的段落使用编号列表（如 <w:numPr><w:numId w:val="5"/>）时，
 * 需要将对应的 numbering.xml 定义转移到目标文档，并重映射 numId
 */
public class NumberingTransfer {
    private static final Logger LOG = LoggerFactory.getLogger(NumberingTransfer.class);

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final Map<String, String> numIdMapping = new HashMap<>();

    public NumberingTransfer(XWPFDocument sourceDoc, XWPFDocument targetDoc) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
    }

    /**
     * 转移拷贝元素中引用的所有编号定义
     *
     * @param copiedElements 已拷贝的 XML 元素列表
     */
    public void transferNumbering(List<XmlObject> copiedElements) {
        // 收集所有引用的 numId
        Set<String> referencedNumIds = new HashSet<>();
        for (XmlObject element : copiedElements) {
            collectNumIds(element, referencedNumIds);
        }

        if (referencedNumIds.isEmpty()) {
            return;
        }

        LOG.info("需要转移 {} 个编号定义", referencedNumIds.size());

        // 转移每个编号定义
        for (String numId : referencedNumIds) {
            transferNumDefinition(numId);
        }

        // 重映射所有拷贝元素中的 numId
        for (XmlObject element : copiedElements) {
            remapNumIds(element);
        }
    }

    /**
     * 收集元素中引用的所有 numId
     */
    private void collectNumIds(XmlObject element, Set<String> numIds) {
        String xml = element.xmlText();
        java.util.regex.Pattern pattern = java.util.regex.Pattern.compile(
            "<w:numId[^>]*w:val=\"(\\d+)\"");
        java.util.regex.Matcher matcher = pattern.matcher(xml);
        while (matcher.find()) {
            numIds.add(matcher.group(1));
        }
    }

    /**
     * 转移一个编号定义（numId -> abstractNum）
     */
    private void transferNumDefinition(String sourceNumId) {
        if (numIdMapping.containsKey(sourceNumId)) {
            return; // 已转移
        }

        try {
            // 通过反射获取 CTNumbering（POI 5.2.5 中 getCTNumbering 不是 public 方法）
            CTNumbering sourceNumbering = getCTNumbering(sourceDoc);
            if (sourceNumbering == null) {
                LOG.debug("源文档没有编号定义");
                return;
            }

            // 查找源 numId 对应的 num 定义
            CTNum sourceNum = null;
            for (CTNum num : sourceNumbering.getNumList()) {
                if (num.getNumId().toString().equals(sourceNumId)) {
                    sourceNum = num;
                    break;
                }
            }

            if (sourceNum == null) {
                LOG.debug("源文档中找不到编号定义: numId={}", sourceNumId);
                return;
            }

            // 获取 abstractNumId
            BigInteger abstractNumId = sourceNum.getAbstractNumId().getVal();

            // 查找源 abstractNum 定义
            CTAbstractNum sourceAbstractNum = null;
            for (CTAbstractNum an : sourceNumbering.getAbstractNumList()) {
                if (an.getAbstractNumId().equals(abstractNumId)) {
                    sourceAbstractNum = an;
                    break;
                }
            }

            if (sourceAbstractNum == null) {
                LOG.debug("源文档中找不到 abstractNum: {}", abstractNumId);
                return;
            }

            // 在目标文档中创建新的 abstractNum 和 num
            XWPFNumbering targetNumbering = targetDoc.createNumbering();

            // 深拷贝 abstractNum 并添加
            CTAbstractNum newAbstractNum = (CTAbstractNum) sourceAbstractNum.copy();
            org.apache.poi.xwpf.usermodel.XWPFAbstractNum xwpfAbstractNum =
                new org.apache.poi.xwpf.usermodel.XWPFAbstractNum(newAbstractNum);
            BigInteger newAbstractNumId = targetNumbering.addAbstractNum(xwpfAbstractNum);

            // 创建新的 num 指向新的 abstractNum
            BigInteger newNumId = targetNumbering.addNum(newAbstractNumId);

            numIdMapping.put(sourceNumId, newNumId.toString());
            LOG.debug("编号定义转移: numId {} -> {}", sourceNumId, newNumId);

        } catch (Exception e) {
            LOG.warn("转移编号定义失败 (numId={}): {}", sourceNumId, e.getMessage());
        }
    }

    /**
     * 通过反射获取文档的 CTNumbering 对象
     */
    private CTNumbering getCTNumbering(XWPFDocument doc) {
        try {
            XWPFNumbering numbering = doc.getNumbering();
            if (numbering == null) return null;
            // 尝试通过反射访问 ctNumbering 字段
            java.lang.reflect.Field field = XWPFNumbering.class.getDeclaredField("ctNumbering");
            field.setAccessible(true);
            return (CTNumbering) field.get(numbering);
        } catch (Exception e) {
            LOG.debug("通过反射获取 CTNumbering 失败: {}", e.getMessage());
            return null;
        }
    }

    /**
     * 重映射元素中的 numId
     */
    private void remapNumIds(XmlObject element) {
        for (Map.Entry<String, String> entry : numIdMapping.entrySet()) {
            String oldVal = entry.getKey();
            String newVal = entry.getValue();
            if (!oldVal.equals(newVal)) {
                String xml = element.xmlText();
                String oldAttr = "w:val=\"" + oldVal + "\"";
                String newAttr = "w:val=\"" + newVal + "\"";
                // 只在 numId 上下文中替换
                String updated = xml.replace(
                    "<w:numId " + oldAttr,
                    "<w:numId " + newAttr);
                if (!updated.equals(xml)) {
                    try {
                        XmlObject newObj = XmlObject.Factory.parse(updated);
                        element.set(newObj);
                    } catch (Exception e) {
                        LOG.warn("重映射 numId 失败: {} -> {}", oldVal, newVal);
                    }
                }
            }
        }
    }
}
