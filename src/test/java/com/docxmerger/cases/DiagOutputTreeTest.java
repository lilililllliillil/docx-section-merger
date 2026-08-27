package com.docxmerger.cases;

import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.BeforeAll;
import org.junit.jupiter.api.Test;

import java.io.FileInputStream;
import java.util.ArrayList;
import java.util.List;

/**
 * 诊断：直接读取已合并输出的 docx，打印章节树结构，定位
 *  - 顶层章节编号（应为 1/2/3...）
 *  - "功能列表"(3.1.1.1) 的去向与子章节
 *  - "运行环境/测试环境/开发环境" 的祖先路径
 * 用于排查 renumberLocal 把插入子树错误地 reroot 到 1.x 的问题。
 */
public class DiagOutputTreeTest {

    private static final String OUT =
            "work/large/2.docx";

    @BeforeAll
    static void setupPoi() {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    private static SectionNode tree() throws Exception {
        try (FileInputStream fis = new FileInputStream(OUT);
             XWPFDocument doc = new XWPFDocument(fis)) {
            return SectionTreeBuilder.build(doc);
        }
    }

    private static List<SectionNode> findByText(SectionNode node, String kw, List<SectionNode> acc) {
        String t = node.getHeadingText();
        if (t != null && t.contains(kw)) acc.add(node);
        for (SectionNode c : node.getChildren()) findByText(c, kw, acc);
        return acc;
    }

    @Test
    void dump() throws Exception {
        // 依赖本机大文件 work/large/2.docx，不存在时跳过（不失败）
        org.junit.jupiter.api.Assumptions.assumeTrue(
                java.nio.file.Files.isRegularFile(java.nio.file.Path.of(OUT)),
                "跳过：需要大文件 " + OUT);
        SectionNode root = tree();

        System.out.println("===== 顶层章节 =====");
        for (SectionNode c : root.getChildren()) {
            System.out.println("  TOP: num=" + c.getSectionNumber()
                    + " lvl=" + c.getHeadingLevel() + " text='" + safe(c.getHeadingText()) + "'"
                    + " children=" + c.getChildren().size());
        }

        System.out.println("===== 查找 功能列表 =====");
        List<SectionNode> fl = findByText(root, "功能列表", new ArrayList<>());
        for (SectionNode n : fl) {
            System.out.println("  功能列表节点: num=" + n.getSectionNumber()
                    + " lvl=" + n.getHeadingLevel() + " children=" + n.getChildren().size());
            for (SectionNode ch : n.getChildren()) {
                System.out.println("      child: num=" + ch.getSectionNumber()
                        + " lvl=" + ch.getHeadingLevel() + " text='" + safe(ch.getHeadingText()) + "'");
            }
        }
        if (fl.isEmpty()) {
            System.out.println("  !! 未找到 功能列表（说明 3.1.1.1 已被重编号）");
        }

        System.out.println("===== 查找 运行环境 / 测试环境 / 开发环境 (含祖先路径) =====");
        for (String kw : new String[]{"运行环境", "测试环境", "开发环境"}) {
            List<SectionNode> hits = findByText(root, kw, new ArrayList<>());
            for (SectionNode h : hits) {
                System.out.println("  '" + kw + "' 节点: num=" + h.getSectionNumber()
                        + " lvl=" + h.getHeadingLevel() + " text='" + safe(h.getHeadingText()) + "'");
                // 祖先路径
                StringBuilder path = new StringBuilder();
                SectionNode cur = h.getParent();
                List<String> anc = new ArrayList<>();
                while (cur != null) {
                    anc.add(0, cur.getSectionNumber() + "(" + safe(cur.getHeadingText()) + ")");
                    cur = cur.getParent();
                }
                path.append(String.join(" / ", anc));
                System.out.println("      祖先路径: " + path);
            }
        }

        System.out.println("===== 直接按编号查找 3.1.1.1 / 3 / 1.1.1.1 =====");
        dumpFind(root, "3.1.1.1");
        dumpFind(root, "3");
        dumpFind(root, "1.1.1.1");

        System.out.println("DUMP_DONE");
    }

    private static void dumpFind(SectionNode root, String num) {
        List<SectionNode> all = new ArrayList<>();
        collect(root, all);
        boolean found = false;
        for (SectionNode n : all) {
            if (num.equals(n.getSectionNumber())) {
                found = true;
                System.out.println("  [" + num + "] FOUND lvl=" + n.getHeadingLevel()
                        + " text='" + safe(n.getHeadingText()) + "'"
                        + " parentNumGuess=" + parentNum(n.getSectionNumber()));
            }
        }
        if (!found) System.out.println("  [" + num + "] NOT FOUND");
    }

    private static void collect(SectionNode n, List<SectionNode> acc) {
        acc.add(n);
        for (SectionNode c : n.getChildren()) collect(c, acc);
    }

    private static String parentNum(String num) {
        int idx = num.lastIndexOf('.');
        return idx < 0 ? "<root>" : num.substring(0, idx);
    }

    private static String safe(String s) {
        if (s == null) return "";
        s = s.replaceAll("\\s+", " ");
        return s.length() > 30 ? s.substring(0, 30) + "…" : s;
    }
}
