package diag;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.normalizer.DocxNormalizer;

import java.nio.file.Path;

public class DiagS5 {
    public static void main(String[] args) throws Exception {
        // 输入路径通过系统属性指定，如 -Ddemo.doc3=C:/docs/3.docx
        String DOC3 = System.getProperty("demo.doc3", "");
        String DOC4 = System.getProperty("demo.doc4", "");

        Path n3 = Path.of("work/_n3_s5.diag.docx");
        Path n4 = Path.of("work/_n4_s5.diag.docx");
        Path merged = Path.of("work/merged_s5.diag.docx");

        DocxNormalizer.normalize(DOC3, n3.toString());
        DocxNormalizer.normalize(DOC4, n4.toString());

        MergePlan plan = new MergePlan(n4, merged);
        plan.addRule(new MergeRule(n3, "3.10.3", "3.5.1.2", MergeRule.InsertMode.SIBLING));
        MergeExecutor.execute(plan);

        System.out.println("S5 诊断产物: " + merged);
    }
}
