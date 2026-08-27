package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import com.docxmerger.util.XmlUtils;
import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFComment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFEndnote;
import org.apache.poi.xwpf.usermodel.XWPFFootnote;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import java.io.InputStream;
import java.math.BigInteger;
import java.nio.charset.StandardCharsets;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 文档部件（脚注 / 尾注 / 批注）转移器。
 *
 * 合并时只拷贝 body 元素（段落、表格、SDT），但正文里常引用定义在其他 part 的
 * 脚注 / 尾注 / 批注。若这些定义不随内容一起转移，打开合并结果时引用会失效、
 * 注释内容丢失。本类在被拷贝的 body 元素中扫描这些引用，把对应的定义
 * （及其内部嵌套的资源，如脚注里的图片）转移到目标文档，并把引用 ID 重映射为
 * 目标文档中不冲突的新 ID。
 */
public class DocumentPartsTransfer {
    private static final Logger LOG = LoggerFactory.getLogger(DocumentPartsTransfer.class);

    private static final String REL_FOOTNOTES = "footnotes";
    private static final String REL_ENDNOTES = "endnotes";
    private static final String REL_COMMENTS = "comments";

    private static final String CT_FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
    private static final String CT_ENDNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
    private static final String CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;
    private final RelationshipTransfer relTransfer;

    /** 已转移的定义 ID 映射，避免重复拷贝 */
    private final Map<String, String> footnoteMap = new HashMap<>();
    private final Map<String, String> endnoteMap = new HashMap<>();
    private final Map<String, String> commentMap = new HashMap<>();

    public DocumentPartsTransfer(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
        this.relTransfer = new RelationshipTransfer(sourceDoc.getPackage(), targetDoc, idGenerator);
    }

    /**
     * 扫描被拷贝元素中的脚注/尾注/批注引用，转移对应定义并重映射引用 ID。
     */
    public void transferReferencedParts(XmlObject copied) {
        Map<String, String> fn = collectAndTransfer(copied, "footnoteReference", this::transferFootnote);
        Map<String, String> en = collectAndTransfer(copied, "endnoteReference", this::transferEndnote);
        Map<String, String> cm = collectAndTransfer(copied, "commentReference", this::transferComment);

        if (!cm.isEmpty()) {
            // 批注的范围标记（commentRangeStart/End）与目标 id 一致，需同步重映射
            applyReplace(copied, "commentRangeStart", cm);
            applyReplace(copied, "commentRangeEnd", cm);
        }
        if (!fn.isEmpty()) applyReplace(copied, "footnoteReference", fn);
        if (!en.isEmpty()) applyReplace(copied, "endnoteReference", en);
        if (!cm.isEmpty()) applyReplace(copied, "commentReference", cm);
    }

    /** 扫描指定引用标签的 id，转移定义，返回 oldId->newId（仅含实际发生变化的项） */
    private Map<String, String> collectAndTransfer(XmlObject copied, String refTag,
                                                    java.util.function.Function<String, String> transferFn) {
        String xml = copied.xmlText();
        Matcher m = Pattern.compile("w:" + refTag + "\\b[^>]*?w:id=\"(-?\\d+)\"").matcher(xml);
        Map<String, String> result = new LinkedHashMap<>();
        while (m.find()) {
            String oldId = m.group(1);
            if (!result.containsKey(oldId)) {
                String newId = transferFn.apply(oldId);
                if (newId != null && !newId.equals(oldId)) {
                    result.put(oldId, newId);
                }
            }
        }
        return result;
    }

    /** 用 oldId->newId 映射，精确替换 copied 中指定标签的 w:id 属性 */
    private void applyReplace(XmlObject copied, String refTag, Map<String, String> map) {
        String xml = copied.xmlText();
        String out = xml;
        for (Map.Entry<String, String> e : map.entrySet()) {
            out = out.replaceAll(
                "(<w:" + refTag + "\\b[^>]*?w:id=\")" + Pattern.quote(e.getKey()) + "(\")",
                "$1" + e.getValue() + "$2");
        }
        if (!out.equals(xml)) {
            try {
                copied.set(XmlObject.Factory.parse(out));
            } catch (Exception ex) {
                LOG.warn("重映射 {} 引用失败: {}", refTag, ex.getMessage());
            }
        }
    }

    // ===================== 脚注 =====================

    public String transferFootnote(String srcId) {
        if (footnoteMap.containsKey(srcId)) return footnoteMap.get(srcId);
        // 分隔/续接脚注（id<=0）无需转移
        if (parseId(srcId) <= 0) {
            footnoteMap.put(srcId, srcId);
            return srcId;
        }
        String newId = doTransfer(srcId, REL_FOOTNOTES, CT_FOOTNOTES, true,
            (srcPart, tgtPart, def) -> {
                CTFtnEdn src = findFootnote(srcId);
                if (src == null) return null;
                CTFtnEdn copy = (CTFtnEdn) src.copy();
                String nid = String.valueOf(idGenerator.nextDocPartId());
                copy.setId(BigInteger.valueOf(Long.parseLong(nid)));
                remapNestedRels(srcPart, tgtPart, copy);
                return copy;
            });
        footnoteMap.put(srcId, newId);
        return newId;
    }

    // ===================== 尾注 =====================

    public String transferEndnote(String srcId) {
        if (endnoteMap.containsKey(srcId)) return endnoteMap.get(srcId);
        if (parseId(srcId) <= 0) {
            endnoteMap.put(srcId, srcId);
            return srcId;
        }
        String newId = doTransfer(srcId, REL_ENDNOTES, CT_ENDNOTES, true,
            (srcPart, tgtPart, def) -> {
                CTFtnEdn src = findEndnote(srcId);
                if (src == null) return null;
                CTFtnEdn copy = (CTFtnEdn) src.copy();
                String nid = String.valueOf(idGenerator.nextDocPartId());
                copy.setId(BigInteger.valueOf(Long.parseLong(nid)));
                remapNestedRels(srcPart, tgtPart, copy);
                return copy;
            });
        endnoteMap.put(srcId, newId);
        return newId;
    }

    // ===================== 批注 =====================

    public String transferComment(String srcId) {
        if (commentMap.containsKey(srcId)) return commentMap.get(srcId);
        String newId = doTransfer(srcId, REL_COMMENTS, CT_COMMENTS, false,
            (srcPart, tgtPart, def) -> {
                CTComment src = findComment(srcId);
                if (src == null) return null;
                CTComment copy = (CTComment) src.copy();
                String nid = String.valueOf(idGenerator.nextDocPartId());
                copy.setId(BigInteger.valueOf(Long.parseLong(nid)));
                remapNestedRels(srcPart, tgtPart, copy);
                return copy;
            });
        commentMap.put(srcId, newId);
        return newId;
    }

    // ===================== 通用转移骨架 =====================

    /**
     * @param seedFootnotes 目标无该 part 时是否写入分隔/续接脚注种子
     * @param copyDef 从源 part 取出指定 id 的定义并改写为目标 id（含嵌套资源重映射）
     * @return 目标 part 上的新定义 id（未找到则返回原 id）
     */
    private String doTransfer(String srcId, String relSuffix, String contentType,
                               boolean seedFootnotes,
                               DefinitionCopier copyDef) {
        try {
            PackagePart srcPart = getSourcePart(relSuffix);
            if (srcPart == null) return srcId;

            PackagePart tgtPart = getOrCreateTargetPart(relSuffix, contentType, seedFootnotes);
            XmlObject def = copyDef.copy(srcPart, tgtPart, null);
            if (def == null) return srcId;

            if (tgtPart instanceof org.apache.poi.openxml4j.opc.PackagePart) {
                // 把定义加入目标 part 的 XML 中
                appendDefinition(tgtPart, relSuffix, def);
            }
            // 返回新 id（取自 def）
            return extractId(def);
        } catch (Exception e) {
            LOG.warn("转移 {} 定义 {} 失败: {}", relSuffix, srcId, e.getMessage());
            return srcId;
        }
    }

    /** 将一份定义（CTFootnote/CTEndnote/CTComment）追加到目标 part 的 XML 中 */
    private void appendDefinition(PackagePart tgtPart, String relSuffix, XmlObject def) throws Exception {
        byte[] data;
        try (InputStream is = tgtPart.getInputStream()) {
            data = is.readAllBytes();
        }
        String xml = new String(data, StandardCharsets.UTF_8);
        String defXml = def.xmlText();
        // 去掉 def 的命名空间声明前缀噪音，直接作为子节点插入到根元素内
        String inserted;
        if ("footnotes".equals(relSuffix)) {
            inserted = insertInside(xml, "</w:footnotes>", defXml);
        } else if ("endnotes".equals(relSuffix)) {
            inserted = insertInside(xml, "</w:endnotes>", defXml);
        } else {
            inserted = insertInside(xml, "</w:comments>", defXml);
        }
        try (var os = tgtPart.getOutputStream()) {
            os.write(inserted.getBytes(StandardCharsets.UTF_8));
        }
    }

    private String insertInside(String xml, String closeTag, String defXml) {
        int idx = xml.indexOf(closeTag);
        if (idx < 0) {
            // 没有闭合标签（理论不会发生），直接追加
            return xml + defXml;
        }
        return xml.substring(0, idx) + defXml + xml.substring(idx);
    }

    /** 取出定义的 id 文本（从类型化对象读取，避免命名空间前缀差异） */
    private String extractId(XmlObject def) {
        if (def instanceof CTFtnEdn) {
            BigInteger id = ((CTFtnEdn) def).getId();
            return id == null ? null : id.toString();
        }
        if (def instanceof CTComment) {
            BigInteger id = ((CTComment) def).getId();
            return id == null ? null : id.toString();
        }
        return null;
    }

    /** 对拷贝出的定义扫描其中的 r:id 并转移到目标 part（含递归嵌套） */
    private void remapNestedRels(PackagePart srcPart, PackagePart tgtPart, XmlObject def) {
        Set<String> rIds = XmlUtils.findRelationshipIds(def);
        if (rIds.isEmpty()) return;
        String xml = def.xmlText();
        String out = xml;
        for (String srcRelId : rIds) {
            String newRelId = relTransfer.transferInto(srcPart, tgtPart, srcRelId);
            if (!newRelId.equals(srcRelId)) {
                out = out.replace("\"" + srcRelId + "\"", "\"" + newRelId + "\"");
            }
        }
        if (!out.equals(xml)) {
            try {
                def.set(XmlObject.Factory.parse(out));
            } catch (Exception e) {
                LOG.debug("重映射定义内 rId 失败: {}", e.getMessage());
            }
        }
    }

    // ===================== part 定位 / 创建 =====================

    private PackagePart getSourcePart(String relSuffix) throws Exception {
        PackagePart docPart = sourceDoc.getPackagePart();
        for (PackageRelationship rel : docPart.getRelationships()) {
            if (rel.getRelationshipType().endsWith(relSuffix) && rel.getTargetMode() != TargetMode.EXTERNAL) {
                return docPart.getRelatedPart(rel);
            }
        }
        return null;
    }

    private PackagePart getOrCreateTargetPart(String relSuffix, String contentType, boolean seedFootnotes)
            throws Exception {
        PackagePart docPart = targetDoc.getPackagePart();
        for (PackageRelationship rel : docPart.getRelationships()) {
            if (rel.getRelationshipType().endsWith(relSuffix) && rel.getTargetMode() != TargetMode.EXTERNAL) {
                return docPart.getRelatedPart(rel);
            }
        }
        // 不存在则创建（part 名必须以 '/' 开头，否则 createPartName 抛 M1.4）
        String baseName = "/word/" + relSuffix + ".xml";
        String name = baseName;
        int i = 1;
        while (targetDoc.getPackage().getPart(PackagingURIHelper.createPartName(name)) != null) {
            name = "/word/" + relSuffix + i + ".xml";
            i++;
        }
        PackagePartName pn = PackagingURIHelper.createPartName(name);
        PackagePart part = targetDoc.getPackage().createPart(pn, contentType);
        docPart.addRelationship(pn, TargetMode.INTERNAL,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + relSuffix,
            idGenerator.nextRelId());

        if (seedFootnotes) {
            // 脚注/尾注 part 必须包含分隔/续接定义，否则 Word 打开报错
            if ("endnotes".equals(relSuffix)) {
                CTEndnotes seed = CTEndnotes.Factory.newInstance();
                addEndnoteSeparator(seed.addNewEndnote(), STFtnEdn.SEPARATOR, -1);
                addEndnoteSeparator(seed.addNewEndnote(), STFtnEdn.CONTINUATION_SEPARATOR, 0);
                try (var os = part.getOutputStream()) {
                    os.write(seed.xmlText().getBytes(StandardCharsets.UTF_8));
                }
            } else {
                CTFootnotes seed = CTFootnotes.Factory.newInstance();
                addSeparator(seed.addNewFootnote(), STFtnEdn.SEPARATOR, -1);
                addSeparator(seed.addNewFootnote(), STFtnEdn.CONTINUATION_SEPARATOR, 0);
                try (var os = part.getOutputStream()) {
                    os.write(seed.xmlText().getBytes(StandardCharsets.UTF_8));
                }
            }
        }
        return part;
    }

    private void addSeparator(CTFtnEdn fn, STFtnEdn.Enum type, int id) {
        fn.setType(type);
        fn.setId(BigInteger.valueOf(id));
        CTP p = fn.addNewP();
        p.addNewPPr().addNewSpacing().setAfter(BigInteger.ZERO);
        CTR r = p.addNewR();
        if (type == STFtnEdn.SEPARATOR) {
            r.addNewSeparator();
        } else {
            r.addNewContinuationSeparator();
        }
    }

    private void addEndnoteSeparator(CTFtnEdn en, STFtnEdn.Enum type, int id) {
        en.setType(type);
        en.setId(BigInteger.valueOf(id));
        CTP p = en.addNewP();
        p.addNewPPr().addNewSpacing().setAfter(BigInteger.ZERO);
        CTR r = p.addNewR();
        if (type == STFtnEdn.SEPARATOR) {
            r.addNewSeparator();
        } else {
            r.addNewContinuationSeparator();
        }
    }

    // ===================== 定义查找 =====================

    private CTFtnEdn findFootnote(String id) {
        int want = parseId(id);
        List<XWPFFootnote> fns = sourceDoc.getFootnotes();
        if (fns != null) {
            for (XWPFFootnote f : fns) {
                CTFtnEdn ct = f.getCTFtnEdn();
                if (ct != null && ct.getId() != null && ct.getId().intValue() == want) return ct;
            }
        }
        return null;
    }

    private CTFtnEdn findEndnote(String id) {
        int want = parseId(id);
        List<XWPFEndnote> ens = sourceDoc.getEndnotes();
        if (ens != null) {
            for (XWPFEndnote e : ens) {
                CTFtnEdn ct = e.getCTFtnEdn();
                if (ct != null && ct.getId() != null && ct.getId().intValue() == want) return ct;
            }
        }
        return null;
    }

    private CTComment findComment(String id) {
        XWPFComment[] cms = sourceDoc.getComments();
        if (cms != null) {
            for (XWPFComment c : cms) {
                if (id.equals(c.getId())) return c.getCtComment();
            }
        }
        return null;
    }

    private static int parseId(String id) {
        try {
            return Integer.parseInt(id);
        } catch (NumberFormatException e) {
            return Integer.MAX_VALUE;
        }
    }

    /** 定义拷贝回调：从源 part 取指定 id 的定义并改写为目标 id */
    private interface DefinitionCopier {
        XmlObject copy(PackagePart srcPart, PackagePart tgtPart, Void none) throws Exception;
    }
}
