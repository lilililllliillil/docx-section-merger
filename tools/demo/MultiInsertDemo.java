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

/** 演示：把 3.docx 的 3.1~3.8 连续插入到 4.docx 的 2.2 章节之后（多规则，逆序写）。产物写入 work/test-output/demos/。 */
public class MultiInsertDemo {
    // 输入路径通过系统属性指定，如 -Ddemo.doc3=C:/docs/3.docx
    static final String DOC3 = System.getProperty("demo.doc3", "");
    static final String DOC4 = System.getProperty("demo.doc4", "");

    static void print(SectionNode n, int d) {
        String indent = "  ".repeat(d);
        System.out.println(indent + n.getSectionNumber() + " " + n.getHeadingText() + " [level=" + n.getHeadingLevel() + "]");
        for (SectionNode c : n.getChildren()) print(c, d + 1);
    }

    public static void main(String[] args) throws Exception {
        Path n3 = Files.createTempFile("n3", ".docx"); DocxNormalizer.normalize(DOC3, n3.toString());
        Path n4 = Files.createTempFile("n4", ".docx"); DocxNormalizer.normalize(DOC4, n4.toString());

        Path out = TestOutput.doc("demos", "multi_merged");
        MergePlan plan = new MergePlan(n4, out);
        // 逆序写规则：3.8,3.7,...,3.1，全部 SIBLING 插入到 2.2 之后
        String[] secs = {"3.8","3.7","3.6","3.5","3.4","3.3","3.2","3.1"};
        for (String s : secs) plan.addRule(new MergeRule(n3, s, "2.2", MergeRule.InsertMode.SIBLING));

        System.out.println("规则数=" + plan.getRules().size() + " (3.8..3.1 逆序)");
        MergeExecutor.execute(plan);

        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(out.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("\n=== 合并后章节树（含 2.1/2.2 及新插入的 3.1~3.8）===");
            print(root, 0);
        }
    }
}
