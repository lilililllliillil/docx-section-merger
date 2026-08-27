package demo;

import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import java.io.FileInputStream;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * 无头校验：复刻 GUI 的 runMerge 核心逻辑（进程内、Path 构造 MergeRule，不做字符串解析，
 * 因此不存在 Windows 路径冒号截断问题），确认合并能正确执行并产出含源章节的输出。
 */
public class GuiEngineCheck {
    public static void main(String[] args) throws Exception {
        // 放宽 POI（小文件其实不需要，但保持与 GUI 一致）
        try {
            Class<?> zsf = Class.forName("org.apache.poi.openxml4j.util.ZipSecureFile");
            zsf.getMethod("setMaxFileCount", int.class).invoke(null, 5_000_000);
            zsf.getMethod("setMaxTextSize", long.class).invoke(null, 512L * 1024 * 1024);
        } catch (Exception ignored) {}

        Path source = Paths.get("fixtures/A.docx");
        Path target = Paths.get("fixtures/B.docx");
        Path out = Paths.get("work/gui_check/merged.docx");
        out.toFile().getParentFile().mkdirs();

        // 复刻 GUI：GuiRule 列表 -> 按 (target,mode) 分组逆序 -> MergeRule
        List<GuiRule> rules = new ArrayList<>();
        rules.add(new GuiRule("2", "第二章", "1", "目标第一章", MergeRule.InsertMode.SIBLING));
        rules.add(new GuiRule("1.1.1", "第一小节", "2.1", "目标第一节", MergeRule.InsertMode.CHILD));

        MergePlan plan = new MergePlan();
        plan.setTargetFile(target);
        plan.setOutputFile(out);
        Map<String, List<GuiRule>> groups = new LinkedHashMap<>();
        for (GuiRule r : rules) groups.computeIfAbsent(r.targetNumber + "|" + r.mode, k -> new ArrayList<>()).add(r);
        for (List<GuiRule> g : groups.values()) {
            List<GuiRule> rev = new ArrayList<>(g);
            java.util.Collections.reverse(rev);
            for (GuiRule r : rev) plan.addRule(new MergeRule(source, r.sourceNumber, r.targetNumber, r.mode));
        }

        System.out.println("规则数: " + plan.getRules().size());
        MergeExecutor.execute(plan);

        // 校验产出
        long size = out.toFile().length();
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(out.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            int count = countHeadings(root);
            boolean hasSrc = containsText(root, "第二章");
            boolean hasChild = containsText(root, "第一小节");
            boolean hasTgt = containsText(root, "目标第一章");
            // 顺序校验：源"第二章"(sibling 插入)应排在被插入的目标"目标第一章"之后
            int idxTgt = firstHeadingIndex(root, "目标第一章");
            int idxSrc = firstHeadingIndex(root, "第二章");
            boolean orderOk = idxSrc > idxTgt && idxTgt >= 0;
            System.out.println("输出大小: " + size + " bytes, 章节数: " + count);
            System.out.println("含源章节(第二章): " + hasSrc + " @index=" + idxSrc);
            System.out.println("含源子章节(第一小节): " + hasChild);
            System.out.println("含目标章节(目标第一章): " + hasTgt + " @index=" + idxTgt);
            System.out.println("顺序正确(第二章在目标第一章之后): " + orderOk);
            if (size > 0 && hasSrc && hasChild && hasTgt && orderOk) {
                System.out.println("RESULT=OK");
            } else {
                System.out.println("RESULT=FAIL");
                System.exit(1);
            }
        }
    }

    private static int countHeadings(SectionNode root) {
        int n = 0;
        java.util.Deque<SectionNode> s = new java.util.ArrayDeque<>(root.getChildren());
        while (!s.isEmpty()) { SectionNode x = s.pop(); if (x.getHeadingLevel() > 0) n++; s.addAll(x.getChildren()); }
        return n;
    }

    private static boolean containsText(SectionNode node, String text) {
        if (node.getHeadingText() != null && node.getHeadingText().contains(text)) return true;
        for (SectionNode c : node.getChildren()) if (containsText(c, text)) return true;
        return false;
    }

    private static int firstHeadingIndex(SectionNode root, String text) {
        int[] idx = { -1 };
        int[] cur = { 0 };
        walk(root, text, idx, cur);
        return idx[0];
    }

    private static void walk(SectionNode node, String text, int[] idx, int[] cur) {
        if (node.getHeadingLevel() > 0) {
            if (idx[0] < 0 && node.getHeadingText() != null && node.getHeadingText().contains(text)) idx[0] = cur[0];
            cur[0]++;
        }
        for (SectionNode c : node.getChildren()) walk(c, text, idx, cur);
    }

    private static class GuiRule {
        final String sourceNumber, sourceTitle, targetNumber, targetTitle;
        final MergeRule.InsertMode mode;
        GuiRule(String sN, String sT, String tN, String tT, MergeRule.InsertMode m) {
            this.sourceNumber = sN; this.sourceTitle = sT; this.targetNumber = tN; this.targetTitle = tT; this.mode = m;
        }
    }
}
