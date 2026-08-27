package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import com.docxmerger.util.XmlUtils;
import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlObject;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.util.*;
import java.util.regex.Pattern;

/**
 * 关系资源转移器 - 处理图片、OLE对象、图表等跨文档资源转移
 */
public class RelationshipTransfer {
    private static final Logger LOG = LoggerFactory.getLogger(RelationshipTransfer.class);

    private final OPCPackage sourcePkg;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;
    /** 已转移的关系映射（源rId -> 目标rId），避免重复转移 */
    private final Map<String, String> transferredRels = new HashMap<>();

    private static final String CT_DOCUMENT =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    /**
     * @param sourcePkg 源文档的 OPC 包（<b>无需构建 XWPF DOM</b>，便于大文件流式合并）。
     *                  若调用方已持有 XWPFDocument，传 {@code sourceDoc.getPackage()} 即可。
     */
    public RelationshipTransfer(OPCPackage sourcePkg, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourcePkg = sourcePkg;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
    }

    /** 源文档主部件（word/document.xml） */
    private PackagePart sourceDocPart() {
        return sourcePkg.getPartsByContentType(CT_DOCUMENT).iterator().next();
    }

    /**
     * 转移一个关系引用及其关联的资源
     * @return 目标文档中的新 rId
     */
    public String transfer(String sourceRelId) {
        // 检查是否已转移
        if (transferredRels.containsKey(sourceRelId)) {
            return transferredRels.get(sourceRelId);
        }

        try {
            PackagePart sourceDocPart = sourceDocPart();
            PackageRelationship sourceRel = sourceDocPart.getRelationship(sourceRelId);
            if (sourceRel == null) {
                LOG.warn("源文档中找不到关系: {}", sourceRelId);
                return sourceRelId;
            }

            String relType = sourceRel.getRelationshipType();
            String targetRelId;

            if (relType.endsWith("/image")) {
                targetRelId = transferImage(sourceRel);
            } else if (relType.endsWith("/hyperlink")) {
                targetRelId = transferHyperlink(sourceRel);
            } else if (relType.endsWith("/oleObject")) {
                targetRelId = transferOleObject(sourceRel);
            } else if (relType.endsWith("/chart")) {
                targetRelId = transferChart(sourceRel);
            } else if (relType.contains("diagram")) {
                targetRelId = transferDiagramPart(sourceRel);
            } else if (relType.endsWith("/package")) {
                targetRelId = transferEmbeddedPackage(sourceRel);
            } else {
                // 通用处理：尝试拷贝底层 part
                targetRelId = transferGeneric(sourceRel);
            }

            transferredRels.put(sourceRelId, targetRelId);
            LOG.debug("关系转移: {} ({}) -> {}", sourceRelId, relType, targetRelId);
            return targetRelId;

        } catch (Exception e) {
            LOG.warn("转移关系 {} 失败: {}", sourceRelId, e.getMessage());
            return sourceRelId;
        }
    }

    /**
     * 转移图片资源
     */
    private String transferImage(PackageRelationship sourceRel) throws Exception {
        PackagePart sourceImagePart = sourceDocPart().getRelatedPart(sourceRel);
        if (sourceImagePart == null) {
            LOG.warn("找不到图片 part: {}", sourceRel.getId());
            return sourceRel.getId();
        }

        // 读取图片数据
        byte[] imageBytes;
        try (InputStream is = sourceImagePart.getInputStream()) {
            imageBytes = is.readAllBytes();
        }

        String contentType = sourceImagePart.getContentType();
        int pictureType = getPictureType(contentType);

        // 添加到目标文档
        String targetRelId = targetDoc.addPictureData(imageBytes, pictureType);
        return targetRelId;
    }

    /**
     * 转移超链接（外部关系）
     */
    private String transferHyperlink(PackageRelationship sourceRel) throws Exception {
        String url = sourceRel.getTargetURI().toString();
        PackageRelationship targetRel = targetDoc.getPackagePart().addExternalRelationship(
            url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink");
        return targetRel.getId();
    }

    /**
     * 转移 OLE 对象
     */
    private String transferOleObject(PackageRelationship sourceRel) throws Exception {
        return transferPartAsIs(sourceRel);
    }

    /**
     * 转移图表
     */
    private String transferChart(PackageRelationship sourceRel) throws Exception {
        return transferPartAsIs(sourceRel);
    }

    /**
     * 转移 SmartArt 图表 part（data/layout/style/colors）
     */
    private String transferDiagramPart(PackageRelationship sourceRel) throws Exception {
        return transferPartAsIs(sourceRel);
    }

    /**
     * 转移嵌入的包
     */
    private String transferEmbeddedPackage(PackageRelationship sourceRel) throws Exception {
        return transferPartAsIs(sourceRel);
    }

    /**
     * 通用 part 转移（直接拷贝字节和关系）
     */
    private String transferGeneric(PackageRelationship sourceRel) throws Exception {
        return transferPartAsIs(sourceRel);
    }

    /**
     * 通用转移方法：将源 part 的内容原样拷贝到目标文档
     */
    private String transferPartAsIs(PackageRelationship sourceRel) throws Exception {
        PackagePart sourcePart = sourceDocPart().getRelatedPart(sourceRel);
        if (sourcePart == null) {
            // 可能是外部关系
            if (sourceRel.getTargetMode() == TargetMode.EXTERNAL) {
                String url = sourceRel.getTargetURI().toString();
                PackageRelationship targetRel = targetDoc.getPackagePart().addExternalRelationship(
                    url, sourceRel.getRelationshipType());
                return targetRel.getId();
            }
            LOG.warn("找不到 part: {}", sourceRel.getId());
            return sourceRel.getId();
        }

        // 读取源 part 内容
        byte[] data;
        try (InputStream is = sourcePart.getInputStream()) {
            data = is.readAllBytes();
        }

        // 在目标包中创建新 part
        String contentType = sourcePart.getContentType();
        String partName = sourcePart.getPartName().getName();
        // 修改文件名以避免冲突
        String ext = "";
        String baseName = partName;
        int dotIdx = partName.lastIndexOf('.');
        if (dotIdx >= 0) {
            ext = partName.substring(dotIdx);
            baseName = partName.substring(0, dotIdx);
        }
        String newPartName = baseName + "_merged_" + idGenerator.nextShapeId() + ext;

        PackagePartName newPartNameObj = PackagingURIHelper.createPartName(newPartName);
        PackagePart targetPart = targetDoc.getPackage().createPart(newPartNameObj, contentType);
        try (var os = targetPart.getOutputStream()) {
            os.write(data);
        }

        // 创建关系
        String targetRelId = idGenerator.nextRelId();
        targetDoc.getPackagePart().addRelationship(
            newPartNameObj, TargetMode.INTERNAL, sourceRel.getRelationshipType(), targetRelId);

        // 递归转移源 part 的关系（包括嵌套在嵌入包内部的图片/子部件，
        // 此前 updatePartRelationship 为空实现会导致嵌套资源 rId 失效）
        for (PackageRelationship subRel : sourcePart.getRelationships()) {
            try {
                String newSubRelId = transferNestedRelationship(sourcePart, targetPart, subRel);
                if (newSubRelId != null) {
                    updatePartRelationship(targetPart, subRel.getId(), newSubRelId);
                }
            } catch (Exception e) {
                LOG.debug("转移子关系 {} 失败: {}", subRel.getId(), e.getMessage());
            }
        }

        return targetRelId;
    }

    /**
     * 在指定的上下文 part 之间转移一个关系（供脚注/尾注/批注等部件内部引用图片等资源时复用）。
     * 等价于文档级的 transfer，但关系建立在 tgtContext 而非文档 part 上，并同样递归处理多层嵌套。
     *
     * @return 在 tgtContext 上建立的新关系 ID
     */
    public String transferInto(PackagePart srcContext, PackagePart tgtContext, String srcRelId) {
        try {
            PackageRelationship srcRel = srcContext.getRelationship(srcRelId);
            if (srcRel == null) return srcRelId;
            return transferNestedRelationship(srcContext, tgtContext, srcRel);
        } catch (Exception e) {
            LOG.warn("在上下文内转移关系 {} 失败: {}", srcRelId, e.getMessage());
            return srcRelId;
        }
    }

    /**
     * 递归转移一个（嵌套）关系：把被引用的 part 字节原样拷入目标包，
     * 在上下文 part（tgtContext）上建立新关系，并继续递归该 part 自身的关系，
     * 从而正确处理「嵌入 Excel 内部的图片」这类多层嵌套资源。
     *
     * @return 在 tgtContext 上建立的新关系 ID；无法转移时返回 null
     */
    private String transferNestedRelationship(PackagePart srcContext, PackagePart tgtContext,
                                               PackageRelationship srcRel) throws Exception {
        // 外部关系：直接复制外部引用
        if (srcRel.getTargetMode() == TargetMode.EXTERNAL) {
            String url = srcRel.getTargetURI().toString();
            String newId = idGenerator.nextRelId();
            tgtContext.addExternalRelationship(url, srcRel.getRelationshipType(), newId);
            return newId;
        }

        PackagePart srcRelated = srcContext.getRelatedPart(srcRel);
        if (srcRelated == null) {
            return null;
        }

        // 读取源 part 内容并按唯一名称拷入目标包
        byte[] data;
        try (InputStream is = srcRelated.getInputStream()) {
            data = is.readAllBytes();
        }
        String newPartName = makeUniquePartName(srcRelated.getPartName().getName());
        PackagePartName newPartNameObj = PackagingURIHelper.createPartName(newPartName);
        PackagePart tgtRelated = targetDoc.getPackage().createPart(
            newPartNameObj, srcRelated.getContentType());
        try (var os = tgtRelated.getOutputStream()) {
            os.write(data);
        }

        // 在上下文 part 上建立指向新 part 的关系
        String newRelId = idGenerator.nextRelId();
        tgtContext.addRelationship(newPartNameObj, TargetMode.INTERNAL,
            srcRel.getRelationshipType(), newRelId);

        // 继续递归该 part 自身的关系（多层嵌套）
        for (PackageRelationship nested : srcRelated.getRelationships()) {
            try {
                String newNestedId = transferNestedRelationship(srcRelated, tgtRelated, nested);
                if (newNestedId != null) {
                    updatePartRelationship(tgtRelated, nested.getId(), newNestedId);
                }
            } catch (Exception e) {
                LOG.debug("转移嵌套关系 {} 失败: {}", nested.getId(), e.getMessage());
            }
        }
        return newRelId;
    }

    /** 基于源 part 名生成目标包内不冲突的唯一 part 名 */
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
        } while (!targetDoc.getPackage().getPartsByName(Pattern.compile(Pattern.quote(candidate))).isEmpty());
        return candidate;
    }

    /**
     * 重写 part 内部的关系引用：把旧的 rId 替换为新的 rId。
     * 此前的空实现会导致「嵌入包内的图片」等嵌套资源的 r:id 指向已失效的旧关系，
     * 打开文档时图片丢失。这里直接对 part 字节做精确替换（rId 在 part 内唯一，
     * 且只会作为关系引用出现）。
     */
    private void updatePartRelationship(PackagePart part, String oldRelId, String newRelId) {
        try {
            byte[] data;
            try (InputStream is = part.getInputStream()) {
                data = is.readAllBytes();
            }
            String xml = new String(data, StandardCharsets.UTF_8);
            String replaced = xml.replace("\"" + oldRelId + "\"", "\"" + newRelId + "\"");
            if (!replaced.equals(xml)) {
                try (var os = part.getOutputStream()) {
                    os.write(replaced.getBytes(StandardCharsets.UTF_8));
                }
            }
        } catch (Exception e) {
            LOG.debug("重写 part 关系引用 {} -> {} 失败: {}", oldRelId, newRelId, e.getMessage());
        }
    }

    /**
     * 根据 content type 获取 POI 图片类型常量
     */
    private static int getPictureType(String contentType) {
        if (contentType == null) return XWPFDocument.PICTURE_TYPE_PNG;
        switch (contentType.toLowerCase()) {
            case "image/png": return XWPFDocument.PICTURE_TYPE_PNG;
            case "image/jpeg":
            case "image/jpg": return XWPFDocument.PICTURE_TYPE_JPEG;
            case "image/gif": return XWPFDocument.PICTURE_TYPE_GIF;
            case "image/bmp": return XWPFDocument.PICTURE_TYPE_BMP;
            case "image/tiff":
            case "image/tif": return XWPFDocument.PICTURE_TYPE_TIFF;
            case "image/svg+xml": return XWPFDocument.PICTURE_TYPE_PNG;  // SVG 不直接支持，降级为 PNG
            case "image/emf": return XWPFDocument.PICTURE_TYPE_EMF;
            case "image/wmf": return XWPFDocument.PICTURE_TYPE_WMF;
            case "image/pict": return XWPFDocument.PICTURE_TYPE_PICT;
            case "image/eps": return XWPFDocument.PICTURE_TYPE_EPS;
            default: return XWPFDocument.PICTURE_TYPE_PNG;
        }
    }
}
