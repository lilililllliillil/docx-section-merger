package com.docxmerger.copier;

import com.docxmerger.util.IdGenerator;
import com.docxmerger.util.XmlUtils;
import org.apache.poi.openxml4j.opc.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.xmlbeans.XmlObject;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.InputStream;
import java.util.*;

/**
 * SmartArt 拷贝器 - 处理 SmartArt 图表的四个关联 part
 *
 * SmartArt 在 .docx 中由四个关联的 part 组成：
 * - data（数据定义）
 * - layout（布局定义）
 * - style（样式定义）
 * - colors（颜色定义）
 * 加上一个渲染用的 drawing part
 */
public class SmartArtCopier {
    private static final Logger LOG = LoggerFactory.getLogger(SmartArtCopier.class);

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final IdGenerator idGenerator;

    public SmartArtCopier(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
    }

    /**
     * 转移 SmartArt 图表的所有关联 part
     *
     * @param sourceRelId 源文档中指向 SmartArt 的关系 ID
     * @return 目标文档中的新关系 ID
     */
    public String transfer(String sourceRelId) {
        try {
            PackagePart sourceDocPart = sourceDoc.getPackagePart();
            PackageRelationship sourceRel = sourceDocPart.getRelationship(sourceRelId);
            if (sourceRel == null) {
                LOG.warn("找不到 SmartArt 关系: {}", sourceRelId);
                return sourceRelId;
            }

            PackagePart sourcePart = sourceDocPart.getRelatedPart(sourceRel);
            if (sourcePart == null) {
                LOG.warn("找不到 SmartArt part: {}", sourceRelId);
                return sourceRelId;
            }

            // 拷贝主 part
            byte[] data;
            try (InputStream is = sourcePart.getInputStream()) {
                data = is.readAllBytes();
            }

            String contentType = sourcePart.getContentType();
            String partName = sourcePart.getPartName().getName();
            String ext = "";
            String baseName = partName;
            int dotIdx = partName.lastIndexOf('.');
            if (dotIdx >= 0) {
                ext = partName.substring(dotIdx);
                baseName = partName.substring(0, dotIdx);
            }
            String newPartName = baseName + "_smart_" + idGenerator.nextShapeId() + ext;
            PackagePartName newPartNameObj = PackagingURIHelper.createPartName(newPartName);
            PackagePart targetPart = targetDoc.getPackage().createPart(newPartNameObj, contentType);
            try (var os = targetPart.getOutputStream()) {
                os.write(data);
            }

            // 创建关系
            String targetRelId = idGenerator.nextRelId();
            targetDoc.getPackagePart().addRelationship(
                newPartNameObj, TargetMode.INTERNAL, sourceRel.getRelationshipType(), targetRelId);

            // 递归处理 SmartArt 的子关系（data/layout/style/colors 互相引用）
            for (PackageRelationship subRel : sourcePart.getRelationships()) {
                copySubPart(sourcePart, targetPart, subRel);
            }

            LOG.debug("SmartArt 转移完成: {} -> {}", sourceRelId, targetRelId);
            return targetRelId;

        } catch (Exception e) {
            LOG.warn("转移 SmartArt 失败: {}", e.getMessage());
            return sourceRelId;
        }
    }

    /**
     * 拷贝子 part（SmartArt 的 data/layout/style/colors）
     */
    private void copySubPart(PackagePart sourceParent, PackagePart targetParent,
                             PackageRelationship subRel) {
        try {
            if (subRel.getTargetMode() == TargetMode.EXTERNAL) {
                String url = subRel.getTargetURI().toString();
                String newRelId = idGenerator.nextRelId();
                targetParent.addExternalRelationship(url, subRel.getRelationshipType(), newRelId);
                return;
            }

            PackagePart subPart = sourceParent.getRelatedPart(subRel);
            if (subPart == null) {
                LOG.debug("跳过空子 part: {}", subRel.getId());
                return;
            }

            byte[] data;
            try (InputStream is = subPart.getInputStream()) {
                data = is.readAllBytes();
            }

            String subPartName = subPart.getPartName().getName();
            String ext = "";
            String baseName = subPartName;
            int dotIdx = subPartName.lastIndexOf('.');
            if (dotIdx >= 0) {
                ext = subPartName.substring(dotIdx);
                baseName = subPartName.substring(0, dotIdx);
            }
            String newSubPartName = baseName + "_sm_" + idGenerator.nextShapeId() + ext;
            PackagePartName newSubPartNameObj = PackagingURIHelper.createPartName(newSubPartName);
            PackagePart newSubPart = targetDoc.getPackage().createPart(
                newSubPartNameObj, subPart.getContentType());
            try (var os = newSubPart.getOutputStream()) {
                os.write(data);
            }

            String newRelId = idGenerator.nextRelId();
            targetParent.addRelationship(
                newSubPartNameObj, TargetMode.INTERNAL, subRel.getRelationshipType(), newRelId);

        } catch (Exception e) {
            LOG.debug("拷贝 SmartArt 子 part 失败: {}", e.getMessage());
        }
    }
}
