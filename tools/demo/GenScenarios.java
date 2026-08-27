package demo;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.*;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

/**
 * 生成 6 个场景的"即时规范化"合并文档到 work/，并可选地打印章节树与正文片段。
 * 用法：
 *   java GenScenarios gen           # 仅生成 work/merged_sN_fresh.docx
 *   java GenScenarios tree s1..s6   # 生成并打印章节树
 *   java GenScenarios text <kw>     # 生成并在全部产物中搜索关键词，打印命中行
 */
public class GenScenarios {

    // 输入/输出路径均可通过系统属性指定（如 -Ddemo.doc3=C:/docs/3.docx），默认输出到 <项目根>/work/
    static final String DOC3 = System.getProperty("demo.doc3", "");
    static final String DOC4 = System.getProperty("demo.doc4", "");
    static final String OUT = System.getProperty("demo.out", "work/");

    /** (名称, 源文件, 源章节号, 目标锚点树号) —— 均以 4.docx 为底 */
    static final Object[][] SCENARIOS = {
        {"s1", DOC3, "1.2", "1.1"}, // 项目背景 插到 参考资料(1.1) 之前
        {"s2", DOC3, "2.2", "2.1"}, // 项目建设内容 插到 项目建设目标(2.1) 之后
        {"s3", DOC3, "3.2", "3.1"}, // 设计规范 插到 总体框架设计(3.1) 之后
        {"s4", DOC3, "3.4.3", "3.3"}, // 系统边界 插到 系统对接设计(3.3) 之后
        {"s5", DOC3, "3.10.3", "3.5.1.2"}, // 运行环境 插到 软件环境(3.5.1.2) 之后
        {"s6", DOC3, "3.8", "3.4"}, // 网络拓扑图 插到 技术选型设计(3.4) 之后
    };

    static Path normalize(String src) throws Exception {
        Path out = Files.createTempFile("norm", ".docx");
        DocxNormalizer.normalize(src, out.toString());
        return out;
    }

    static Path mergeSibling(Path base, Path source, String srcNum, String tgtNum, String outName) throws Exception {
        Path merged = Path.of(OUT + outName);
        MergePlan plan = new MergePlan(base, merged);
        plan.addRule(new MergeRule(source, srcNum, tgtNum, MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);
        return merged;
    }

    static String fullText(Path p) throws Exception {
        StringBuilder sb = new StringBuilder();
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            for (IBodyElement e : doc.getBodyElements()) {
                if (e instanceof XWPFParagraph) {
                    sb.append(((XWPFParagraph) e).getText()).append("\n");
                }
            }
        }
        return sb.toString();
    }

    static void printTree(Path p) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            printNode(root, 0);
        }
    }

    static void printNode(SectionNode n, int depth) {
        String indent = "  ".repeat(depth);
        System.out.println(indent + n.getSectionNumber() + " " + n.getHeadingText() + " [level=" + n.getHeadingLevel() + "]");
        for (SectionNode c : n.getChildren()) printNode(c, depth + 1);
    }

    public static void main(String[] args) throws Exception {
        String mode = args.length > 0 ? args[0] : "gen";
        Path n3 = normalize(DOC3);
        Path n4 = normalize(DOC4);

        if (mode.equals("gen") || mode.equals("tree")) {
            for (Object[] sc : SCENARIOS) {
                String name = (String) sc[0];
                Path merged = mergeSibling(n4, n3, (String) sc[2], (String) sc[3], "merged_" + name + "_fresh.docx");
                System.out.println("=== " + name + " -> " + merged.getFileName() + " ===");
                if (mode.equals("tree")) printTree(merged);
            }
        }

        if (mode.equals("text") && args.length > 1) {
            String kw = args[1];
            for (Object[] sc : SCENARIOS) {
                String name = (String) sc[0];
                Path merged = Path.of(OUT + "merged_" + name + "_fresh.docx");
                String t = fullText(merged);
                System.out.println("--- " + name + " 命中 [" + kw + "] ---");
                for (String line : t.split("\n")) {
                    if (line.contains(kw)) System.out.println("  " + line);
                }
            }
        }
    }
}
