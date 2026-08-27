import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import java.io.FileInputStream;
import java.nio.file.Path;

public class DiagTree {
    public static void main(String[] a) throws Exception {
        String path = a.length > 0 ? a[0] : "work/_n4_s5.diag.docx";
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(Path.of(path).toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            System.out.println("==== TREE: " + path + " ====");
            print(root, 0);
        }
    }
    private static void print(SectionNode n, int depth) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < depth; i++) sb.append("  ");
        if (n.getHeadingLevel() > 0) {
            sb.append(n.getSectionNumber())
              .append(" [L").append(n.getHeadingLevel()).append("] ")
              .append(n.getHeadingText())
              .append(" (children=").append(n.getChildren().size()).append(")");
            System.out.println(sb);
        }
        for (SectionNode c : n.getChildren()) print(c, depth + 1);
    }
}
