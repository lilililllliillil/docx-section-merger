package demo;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.util.TestOutput;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;

/** 演示：用区间语法 "3.1-3.8" 一键展开多章节插入（自动逆序）。产物写入 work/test-output/demos/。 */
public class RangeInsertDemo {
    // 输入路径通过系统属性指定，如 -Ddemo.doc3=C:/docs/3.docx
    static final String DOC3 = System.getProperty("demo.doc3", "");
    static final String DOC4 = System.getProperty("demo.doc4", "");

    static void print(SectionNode n, int d) {
        String indent = "  ".repeat(d);
        System.out.println(indent + n.getSectionNumber() + " " + n.getHeadingText() + " [level=" + n.getHeadingLevel() + "]");
        for (SectionNode c : n.getChildren()) print(c, d + 1);
    }

    public static void main(String[] args) throws Exception {
        // 区间语法要求源路径不含盘符冒号（C:），故用相对路径的固定产物目录。
        Path n3 = TestOutput.doc("demos", "range_n3_normalized"); DocxNormalizer.normalize(DOC3, n3.toString());
        Path n4 = TestOutput.doc("demos", "range_n4_normalized"); DocxNormalizer.normalize(DOC4, n4.toString());

        // 区间语法（同源多规则，自动展开 + 逆序）
        String ruleStr = n3.toString() + ":3.1-3.8->2.2:sibling";
        System.out.println("输入规则字符串: " + ruleStr);
        java.util.List<MergeRule> rules = MergeRule.parseList(ruleStr);
        System.out.println("展开为 " + rules.size() + " 条规则（应逆序 3.8..3.1）：");
        for (MergeRule r : rules) System.out.println("   " + r);

        Path out = TestOutput.doc("demos", "range_merged");
        MergePlan plan = new MergePlan(n4, out);
        for (MergeRule r : rules) plan.addRule(r);
        MergeExecutor.execute(plan);

        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(out.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("\n=== 合并后章节树（2.2 之后应为 2.3~2.10，顺序与源 3.1~3.8 一致）===");
            print(root, 0);
        }
    }
}
