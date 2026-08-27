package com.docxmerger.util;

import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.openxml4j.opc.PackageRelationship;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFNumbering;
import org.apache.poi.xwpf.usermodel.XWPFNum;
import org.apache.poi.xwpf.usermodel.XWPFAbstractNum;
import org.apache.poi.xwpf.usermodel.XWPFComment;
import org.apache.poi.xwpf.usermodel.XWPFEndnote;
import org.apache.poi.xwpf.usermodel.XWPFFootnote;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBookmark;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;

import java.math.BigInteger;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

/**
 * 生成不与目标文档冲突的唯一 ID（rId、shapeId、bookmarkId、numId、abstractNumId、styleId）
 */
public class IdGenerator {
    private int rIdCounter = 1000;
    private long shapeIdCounter = 100000;
    private int bookmarkIdCounter = 10000;
    private long numIdCounter = 100;
    private long absNumIdCounter = 100;
    private int styleIdCounter = 1000;
    private int docPartIdCounter = 1000;

    private final Set<String> usedRIds = new HashSet<>();
    private final Set<Long> usedShapeIds = new HashSet<>();
    private final Set<Integer> usedBookmarkIds = new HashSet<>();
    private final Set<BigInteger> usedNumIds = new HashSet<>();
    private final Set<BigInteger> usedAbsIds = new HashSet<>();
    private final Set<String> usedStyleIds = new HashSet<>();
    /** 脚注/尾注/批注 等文档部件里引用的整数 ID（三类部件各自独立，但用同一计数器避免跨部件意外重复） */
    private final Set<Integer> usedDocPartIds = new HashSet<>();

    public IdGenerator() {}

    /**
     * 初始化：扫描目标文档中已有的 ID
     */
    public void initFromDocument(XWPFDocument doc) {
        // 扫描已有的关系 ID
        try {
            PackagePart docPart = doc.getPackagePart();
            for (PackageRelationship rel : docPart.getRelationships()) {
                usedRIds.add(rel.getId());
            }
        } catch (Exception ignored) {}

        // 扫描已有的书签 ID（通过 POI 段落 API）
        try {
            List<XWPFParagraph> paragraphs = doc.getParagraphs();
            for (XWPFParagraph p : paragraphs) {
                CTP ctp = p.getCTP();
                for (Object bm : ctp.getBookmarkStartList()) {
                    if (bm instanceof CTBookmark) {
                        usedBookmarkIds.add(((CTBookmark) bm).getId().intValue());
                    }
                }
            }
        } catch (Exception ignored) {}

        // 扫描已有的编号 ID（numId / abstractNumId）
        try {
            XWPFNumbering num = doc.getNumbering();
            if (num != null) {
                for (XWPFNum n : num.getNums()) {
                    usedNumIds.add(n.getCTNum().getNumId());
                }
                for (XWPFAbstractNum a : num.getAbstractNums()) {
                    usedAbsIds.add(a.getCTAbstractNum().getAbstractNumId());
                }
            }
        } catch (Exception ignored) {}

        // 扫描已有的样式 ID
        try {
            CTStyles ctStyles = doc.getStyle();
            if (ctStyles != null) {
                for (CTStyle s : ctStyles.getStyleList()) {
                    usedStyleIds.add(s.getStyleId());
                }
            }
        } catch (Exception ignored) {}

        // 扫描已有的脚注/尾注/批注 ID（避免新加的部件 ID 与之冲突）
        try {
            List<XWPFFootnote> fns = doc.getFootnotes();
            if (fns != null) {
                for (XWPFFootnote f : fns) {
                    if (f.getId() != null) usedDocPartIds.add(f.getId().intValue());
                }
            }
        } catch (Exception ignored) {}
        try {
            List<XWPFEndnote> ens = doc.getEndnotes();
            if (ens != null) {
                for (XWPFEndnote e : ens) {
                    if (e.getId() != null) usedDocPartIds.add(e.getId().intValue());
                }
            }
        } catch (Exception ignored) {}
        try {
            XWPFComment[] cms = doc.getComments();
            if (cms != null) {
                for (XWPFComment c : cms) {
                    if (c.getId() != null) usedDocPartIds.add(Integer.parseInt(c.getId()));
                }
            }
        } catch (Exception ignored) {}
    }

    /** 生成下一个不冲突的文档部件 ID（脚注/尾注/批注共用） */
    public int nextDocPartId() {
        int id;
        do {
            id = docPartIdCounter++;
        } while (usedDocPartIds.contains(id));
        usedDocPartIds.add(id);
        return id;
    }

    /** 生成下一个不冲突的 rId */
    public String nextRelId() {
        String rId;
        do {
            rId = "rId" + (rIdCounter++);
        } while (usedRIds.contains(rId));
        usedRIds.add(rId);
        return rId;
    }

    /** 生成下一个不冲突的 shape ID */
    public long nextShapeId() {
        long id;
        do {
            id = shapeIdCounter++;
        } while (usedShapeIds.contains(id));
        usedShapeIds.add(id);
        return id;
    }

    /** 生成下一个不冲突的 bookmark ID */
    public int nextBookmarkId() {
        int id;
        do {
            id = bookmarkIdCounter++;
        } while (usedBookmarkIds.contains(id));
        usedBookmarkIds.add(id);
        return id;
    }

    /** 生成下一个不冲突的 numId */
    public BigInteger nextNumId() {
        BigInteger id;
        do {
            id = BigInteger.valueOf(numIdCounter++);
        } while (usedNumIds.contains(id));
        usedNumIds.add(id);
        return id;
    }

    /** 生成下一个不冲突的 abstractNumId */
    public BigInteger nextAbstractNumId() {
        BigInteger id;
        do {
            id = BigInteger.valueOf(absNumIdCounter++);
        } while (usedAbsIds.contains(id));
        usedAbsIds.add(id);
        return id;
    }

    /** 生成下一个不冲突的（合并专用）样式 ID，避免与目标的同名样式冲突 */
    public String nextStyleId(String base) {
        String id;
        int i = 0;
        do {
            id = base + "_m" + (styleIdCounter++);
        } while (usedStyleIds.contains(id));
        usedStyleIds.add(id);
        return id;
    }
}
