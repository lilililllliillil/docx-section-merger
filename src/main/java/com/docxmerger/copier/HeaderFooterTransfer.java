package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import com.docxmerger.util.XmlUtils;
import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import javax.xml.stream.XMLInputFactory;
import javax.xml.stream.XMLOutputFactory;
import javax.xml.stream.XMLStreamReader;
import javax.xml.stream.XMLStreamWriter;
import java.io.InputStream;
import java.io.StringWriter;
import java.nio.charset.StandardCharsets;
import java.util.*;

/**
 * 页眉 / 页脚转移器。
 *
 * <p>合并时只拷贝 body 元素，源文档的页眉/页脚（定义在不同 part，由 sectPr 的
 * headerReference/footerReference 引用）会随内容一起丢失。本类把源文档的页眉/页脚
 * 部件（及其内部图片等资源）转移到目标包，并在目标文档缺少 sectPr 时把源文档的
 * 页眉/页脚引用带过去，使合并结果至少保留一份可用的页眉/页脚。</p>
 *
 * <p><b>重构点（大文件优化）：</b>原实现接收 {@code XWPFDocument sourceDoc}，会迫使合并前
 * 把整篇 243MB 源文档解析成 XWPF DOM（峰值堆 ~1.9GB）。现改为接收<b>源文档的
 * {@code OPCPackage}</b>——仅做字节级部件复制，<b>不构建任何 XWPF DOM</b>，从而与
 * {@code StreamingSourceExtractor} 配合，使源侧全程不出现整篇 DOM，峰值堆从 ~1.9GB
 * 降到片段级（数十 MB）。仅 body 末尾 sectPr 用轻量 StAX 提取其 XML 片段后局部解析，
 * 绝不解析整篇 document.xml。</p>
 */
public class HeaderFooterTransfer {
    private static final Logger LOG = LoggerFactory.getLogger(HeaderFooterTransfer.class);

    private static final String NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String CT_DOCUMENT =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    private final OPCPackage sourcePkg;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;
    private final RelationshipTransfer relTransfer;

    private final Map<String, String> headerMap = new HashMap<>();
    private final Map<String, String> footerMap = new HashMap<>();
    private boolean done = false;

    public HeaderFooterTransfer(OPCPackage sourcePkg, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourcePkg = sourcePkg;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
        this.relTransfer = new RelationshipTransfer(sourcePkg, targetDoc, idGenerator);
    }

    /** 执行页眉/页脚转移（幂等） */
    public void transfer() {
        if (done) return;
        done = true;
        try {
            transferParts("header", headerMap);
            transferParts("footer", footerMap);
            carrySectPr();
        } catch (Exception e) {
            LOG.warn("页眉/页脚转移失败（不影响正文合并）: {}", e.getMessage());
        }
    }

    private PackagePart sourceDocPart() {
        return sourcePkg.getPartsByContentType(CT_DOCUMENT).iterator().next();
    }

    private void transferParts(String relSuffix, Map<String, String> map) throws Exception {
        PackagePart srcDocPart = sourceDocPart();
        String relType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + relSuffix;
        for (PackageRelationship rel : srcDocPart.getRelationships()) {
            if (!rel.getRelationshipType().equals(relType) || rel.getTargetMode() == TargetMode.EXTERNAL) {
                continue;
            }
            PackagePart srcPart = srcDocPart.getRelatedPart(rel);
            if (srcPart == null) continue;

            byte[] data;
            try (InputStream is = srcPart.getInputStream()) {
                data = is.readAllBytes();
            }
            String newName = makeUniquePartName(srcPart.getPartName().getName());
            PackagePartName pn = PackagingURIHelper.createPartName(newName);
            PackagePart tgtPart = targetDoc.getPackage().createPart(pn, srcPart.getContentType());
            try (var os = tgtPart.getOutputStream()) {
                os.write(data);
            }
            String newRelId = idGenerator.nextRelId();
            targetDoc.getPackagePart().addRelationship(pn, TargetMode.INTERNAL, relType, newRelId);
            map.put(rel.getId(), newRelId);

            // 重映射页眉/页脚内部引用的资源（如图片）
            remapInternalRels(srcPart, tgtPart);
        }
    }

    private void remapInternalRels(PackagePart srcPart, PackagePart tgtPart) {
        try {
            byte[] data;
            try (InputStream is = srcPart.getInputStream()) {
                data = is.readAllBytes();
            }
            String xml = new String(data, StandardCharsets.UTF_8);
            Set<String> rIds = new LinkedHashSet<>();
            java.util.regex.Matcher m = java.util.regex.Pattern.compile("rId\\d+").matcher(xml);
            while (m.find()) rIds.add(m.group());

            String out = xml;
            for (String srcRelId : rIds) {
                String newRelId = relTransfer.transferInto(srcPart, tgtPart, srcRelId);
                if (!newRelId.equals(srcRelId)) {
                    out = out.replace("\"" + srcRelId + "\"", "\"" + newRelId + "\"");
                }
            }
            if (!out.equals(xml)) {
                try (var os = tgtPart.getOutputStream()) {
                    os.write(out.getBytes(StandardCharsets.UTF_8));
                }
            }
        } catch (Exception e) {
            LOG.debug("重映射页眉/页脚内部 rId 失败: {}", e.getMessage());
        }
    }

    /** 目标文档缺 sectPr 时，把源文档 body sectPr 的页眉/页脚引用带过去 */
    private void carrySectPr() {
        CTSectPr srcSectPr = extractBodySectPr();
        if (srcSectPr == null) return;

        boolean hasRef = srcSectPr.getHeaderReferenceList().size() > 0
                || srcSectPr.getFooterReferenceList().size() > 0;
        if (!hasRef) return;

        CTBody tgtBody = targetDoc.getDocument().getBody();
        if (tgtBody.getSectPr() != null) {
            // 目标已有自己的节属性，不覆盖（避免破坏其版式/页眉页脚）
            return;
        }

        CTSectPr copy = (CTSectPr) srcSectPr.copy();
        // 重映射 header/footer 引用 rId
        for (CTHdrFtrRef ref : copy.getHeaderReferenceList()) {
            if (headerMap.containsKey(ref.getId())) ref.setId(headerMap.get(ref.getId()));
        }
        for (CTHdrFtrRef ref : copy.getFooterReferenceList()) {
            if (footerMap.containsKey(ref.getId())) ref.setId(footerMap.get(ref.getId()));
        }
        tgtBody.setSectPr(copy);
    }

    /**
     * 轻量提取源文档 body 末尾的 sectPr XML 片段（StAX 扫描，不解析整篇 document.xml，
     * 避免 243MB DOM）。返回解析后的 CTSectPr，无则 null。
     */
    private CTSectPr extractBodySectPr() {
        try {
            PackagePart docPart = sourceDocPart();
            XMLInputFactory inF = XMLInputFactory.newFactory();
            try (InputStream is = docPart.getInputStream()) {
                XMLStreamReader r = inF.createXMLStreamReader(is);
                int depth = 0;
                boolean inBody = false;
                Deque<String> ancestors = new ArrayDeque<>();
                String sectPrXml = null;
                while (r.hasNext()) {
                    int ev = r.next();
                    if (ev == javax.xml.stream.XMLStreamConstants.START_ELEMENT) {
                        String ln = r.getLocalName();
                        if (!inBody) {
                            if ("body".equals(ln)) inBody = true;
                            continue;
                        }
                        depth++;
                        ancestors.push(ln);
                        if ("sectPr".equals(ln) && ancestors.size() == 1) {
                            // body 的直接子元素 sectPr：捕获其完整 XML
                            sectPrXml = captureElementXml(r);
                        }
                    } else if (ev == javax.xml.stream.XMLStreamConstants.END_ELEMENT) {
                        if (inBody && depth > 0) {
                            depth--;
                            ancestors.pop();
                        }
                    }
                }
                if (sectPrXml == null) return null;
                // 局部解析 sectPr（小块 XML），安全
                return CTSectPr.Factory.parse(sectPrXml);
            }
        } catch (Exception e) {
            LOG.debug("提取源 body sectPr 失败（跳过）: {}", e.getMessage());
            return null;
        }
    }

    /** 从当前 sectPr START 元素起，读出其完整 XML 字符串（含子元素，命名空间自动修复） */
    private String captureElementXml(XMLStreamReader r) throws Exception {
        StringWriter sw = new StringWriter();
        XMLOutputFactory outF = XMLOutputFactory.newFactory();
        outF.setProperty(XMLOutputFactory.IS_REPAIRING_NAMESPACES, Boolean.TRUE);
        XMLStreamWriter w = outF.createXMLStreamWriter(sw);
        int depth = 0;
        // r 当前位于 sectPr 的 START_ELEMENT：写出起始元素（命名空间 + 属性）
        w.writeStartElement(r.getPrefix(), r.getLocalName(), r.getNamespaceURI());
        for (int i = 0; i < r.getAttributeCount(); i++) {
            w.writeAttribute(r.getAttributePrefix(i), r.getAttributeNamespace(i),
                    r.getAttributeLocalName(i), r.getAttributeValue(i));
        }
        depth = 1;
        while (depth > 0) {
            int ev = r.next();
            if (ev == javax.xml.stream.XMLStreamConstants.START_ELEMENT) {
                w.writeStartElement(r.getPrefix(), r.getLocalName(), r.getNamespaceURI());
                for (int i = 0; i < r.getAttributeCount(); i++) {
                    w.writeAttribute(r.getAttributePrefix(i), r.getAttributeNamespace(i),
                            r.getAttributeLocalName(i), r.getAttributeValue(i));
                }
                depth++;
            } else if (ev == javax.xml.stream.XMLStreamConstants.END_ELEMENT) {
                w.writeEndElement();
                depth--;
            } else if (ev == javax.xml.stream.XMLStreamConstants.CHARACTERS) {
                w.writeCharacters(r.getText());
            } else if (ev == javax.xml.stream.XMLStreamConstants.CDATA) {
                w.writeCData(r.getText());
            }
        }
        w.close();
        return sw.toString();
    }

    private String makeUniquePartName(String partName) {
        String ext = "";
        String base = partName;
        int dotIdx = partName.lastIndexOf('.');
        if (dotIdx >= 0) {
            ext = partName.substring(dotIdx);
            base = partName.substring(0, dotIdx);
        }
        String candidate;
        do {
            candidate = base + "_m" + idGenerator.nextShapeId() + ext;
            boolean exists;
            try {
                exists = targetDoc.getPackage().getPart(PackagingURIHelper.createPartName(candidate)) != null;
            } catch (Exception e) {
                exists = false;
            }
            if (!exists) return candidate;
        } while (true);
    }
}
