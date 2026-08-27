package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

import java.math.BigInteger;
import java.util.HashMap;
import java.util.LinkedHashSet;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 样式与编号转移器。
 *
 * 合并时，被插入章节引用的段落样式、字符样式、列表编号（方块/对钩等列表符号）
 * 可能只存在于源文档、目标文档中缺失或 ID 冲突。本类在拷贝元素前/后确保这些
 * 定义被转移到目标文档，并重映射引用，从而保留源文档的独特样式与列表装饰。
 */
public class StyleNumberingTransfer {

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;

    /** 源样式ID -> 目标样式ID（相同模板下通常相等，无需拷贝） */
    private final Map<String, String> styleMap = new HashMap<>();
    /** 源 numId -> 目标 numId */
    private final Map<BigInteger, BigInteger> numMap = new HashMap<>();

    public StyleNumberingTransfer(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
    }

    /**
     * 确保目标文档中存在源段落/字符样式；若缺失或不同则拷贝（重命名以避免冲突）。
     * 返回应在拷贝元素中使用的目标样式ID。
     */
    public String transferStyle(String srcStyleId) {
        if (srcStyleId == null || srcStyleId.isEmpty()) return srcStyleId;
        if (styleMap.containsKey(srcStyleId)) return styleMap.get(srcStyleId);

        // 源/目标文档可能没有样式表（如 POI 新建的空白文档）：直接复用原 ID，不做转移
        XWPFStyles srcStyles = sourceDoc.getStyles();
        if (srcStyles == null) {
            styleMap.put(srcStyleId, srcStyleId);
            return srcStyleId;
        }
        XWPFStyle src = srcStyles.getStyle(srcStyleId);
        if (src == null) {
            // 源里也没有该样式（异常情况），原样返回
            styleMap.put(srcStyleId, srcStyleId);
            return srcStyleId;
        }

        XWPFStyles tgtStyles = targetDoc.getStyles();
        if (tgtStyles == null) {
            // 目标无样式表：无法对比/写入，原样返回
            styleMap.put(srcStyleId, srcStyleId);
            return srcStyleId;
        }
        XWPFStyle existing = tgtStyles.getStyle(srcStyleId);
        if (existing != null && stylesEqual(existing, src)) {
            // 目标已有且定义一致（同一模板场景），直接复用
            styleMap.put(srcStyleId, srcStyleId);
            return srcStyleId;
        }

        // 拷贝到目标，使用新ID避免覆盖目标同名样式
        String newId = idGenerator.nextStyleId(srcStyleId);
        try {
            CTStyle copy = (CTStyle) src.getCTStyle().copy();
            copy.setStyleId(newId);
            // 修正 basedOn：若依赖另一个源样式，递归转移
            if (copy.isSetBasedOn()) {
                String basedOnSrc = copy.getBasedOn().getVal();
                String basedOnTgt = transferStyle(basedOnSrc);
                copy.getBasedOn().setVal(basedOnTgt);
            }
            XWPFStyle newStyle = new XWPFStyle(copy, tgtStyles);
            tgtStyles.addStyle(newStyle);
        } catch (Exception e) {
            // 拷贝失败，退化为原ID（目标可能有同名样式可用）
            newId = srcStyleId;
        }
        styleMap.put(srcStyleId, newId);
        return newId;
    }

    /**
     * 确保目标文档中存在源列表编号（abstractNum + num）。返回应在拷贝元素中使用的目标 numId。
     */
    public BigInteger transferNumbering(BigInteger srcNumId) {
        if (srcNumId == null) return null;
        if (numMap.containsKey(srcNumId)) return numMap.get(srcNumId);

        XWPFNumbering srcNum = sourceDoc.getNumbering();
        XWPFNum srcN = srcNum == null ? null : srcNum.getNum(srcNumId);
        if (srcN == null) {
            numMap.put(srcNumId, srcNumId);
            return srcNumId;
        }

        try {
            BigInteger srcAbsId = srcN.getCTNum().getAbstractNumId().getVal();
            XWPFAbstractNum srcAbs = srcNum.getAbstractNum(srcAbsId);
            CTAbstractNum copyAbsCT = (CTAbstractNum) srcAbs.getCTAbstractNum().copy();
            BigInteger newAbsId = idGenerator.nextAbstractNumId();
            copyAbsCT.setAbstractNumId(newAbsId);

            XWPFAbstractNum newAbs = new XWPFAbstractNum(copyAbsCT);
            BigInteger assignedAbsId = targetDoc.getNumbering().addAbstractNum(newAbs);

            BigInteger newNumId = idGenerator.nextNumId();
            targetDoc.getNumbering().addNum(newNumId, assignedAbsId);

            numMap.put(srcNumId, newNumId);
            return newNumId;
        } catch (Exception e) {
            // 拷贝失败，退化为原ID
            numMap.put(srcNumId, srcNumId);
            return srcNumId;
        }
    }

    /**
     * 扫描拷贝后的 XML 中引用到的所有样式（pStyle/rStyle）与列表编号（numId），
     * 确保这些定义已转移到目标文档，并把引用重映射到目标ID。
     */
    public void remapReferences(XmlObject copied) {
        try {
            String xml = copied.xmlText();
            // 短路：段落/表格若不含任何样式或编号引用，无需转移与重映射，
            // 省去后续正则收集与（可能触发的）整段重解析（XmlObject.Factory.parse）。
            if (!xml.contains("w:pStyle") && !xml.contains("w:rStyle") && !xml.contains("w:numId")) {
                return;
            }

            // 1. 收集引用到的样式ID与编号ID
            Set<String> styleIds = new LinkedHashSet<>();
            Matcher ms = Pattern.compile("w:(?:pStyle|rStyle) w:val=\"([^\"]+)\"").matcher(xml);
            while (ms.find()) styleIds.add(ms.group(1));

            Set<BigInteger> numIds = new LinkedHashSet<>();
            Matcher mn = Pattern.compile("w:numId w:val=\"(\\d+)\"").matcher(xml);
            while (mn.find()) numIds.add(new BigInteger(mn.group(1)));

            // 2. 转移定义（填充 styleMap / numMap）
            for (String s : styleIds) transferStyle(s);
            for (BigInteger n : numIds) transferNumbering(n);

            // 3. 重映射引用
            String replaced = xml;
            for (Map.Entry<String, String> e : styleMap.entrySet()) {
                if (!e.getKey().equals(e.getValue())) {
                    replaced = replaced.replace("w:pStyle w:val=\"" + e.getKey() + "\"",
                                                 "w:pStyle w:val=\"" + e.getValue() + "\"");
                    replaced = replaced.replace("w:rStyle w:val=\"" + e.getKey() + "\"",
                                                 "w:rStyle w:val=\"" + e.getValue() + "\"");
                }
            }
            for (Map.Entry<BigInteger, BigInteger> e : numMap.entrySet()) {
                if (!e.getKey().equals(e.getValue())) {
                    replaced = replaced.replace("w:numId w:val=\"" + e.getKey() + "\"",
                                                 "w:numId w:val=\"" + e.getValue() + "\"");
                }
            }
            if (!replaced.equals(xml)) {
                XmlObject newObj = XmlObject.Factory.parse(replaced);
                copied.set(newObj);
            }
        } catch (Exception e) {
            // 重映射失败不影响主体拷贝
        }
    }

    /**
     * 将源样式拷贝到目标文档中的一个“中性”新ID（ID 中不含 heading/标题 关键字），
     * 使 HeadingDetector 不会仅凭样式名误判层级，从而依赖 outlineLvl / 文本编号判断。
     * 用于层级发生变化的插入标题：保留源文档的视觉样式，同时保证层级正确。
     */
    public String copyToNeutralStyle(String srcStyleId) {
        String key = "NEUTRAL:" + srcStyleId;
        if (styleMap.containsKey(key)) return styleMap.get(key);

        // 源/目标无样式表时无法创建中性样式：返回 null 由调用方保留原样式
        // （outlineLvl 已保证层级，样式名不再影响 HeadingDetector 判定）
        XWPFStyles srcStyles = sourceDoc.getStyles();
        XWPFStyles tgtStyles = targetDoc.getStyles();
        if (srcStyles == null || tgtStyles == null) {
            return null;
        }
        XWPFStyle src = srcStyles.getStyle(srcStyleId);
        if (src == null) {
            styleMap.put(key, srcStyleId);
            return srcStyleId;
        }
        String newId = idGenerator.nextStyleId("MergedH");
        try {
            CTStyle copy = (CTStyle) src.getCTStyle().copy();
            copy.setStyleId(newId);
            if (copy.isSetBasedOn()) {
                String basedOnTgt = transferStyle(copy.getBasedOn().getVal());
                copy.getBasedOn().setVal(basedOnTgt);
            }
            XWPFStyle newStyle = new XWPFStyle(copy, tgtStyles);
            tgtStyles.addStyle(newStyle);
        } catch (Exception e) {
            newId = srcStyleId;
        }
        styleMap.put(key, newId);
        return newId;
    }

    private static boolean stylesEqual(XWPFStyle a, XWPFStyle b) {
        try {
            return a.getCTStyle().xmlText().equals(b.getCTStyle().xmlText());
        } catch (Exception e) {
            return false;
        }
    }
}
