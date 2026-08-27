import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.model.SectionNode;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import java.io.FileInputStream;
import java.nio.file.Path;

public class GuiOpenCheck {
    public static void main(String[] a) throws Exception {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
        // 用法: java GuiOpenCheck <file.docx>（文件路径通过参数传入）
        if (a.length < 1) {
            System.err.println("用法: java GuiOpenCheck <file.docx>");
            return;
        }
        Path p = Path.of(a[0]);
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(p.toFile()))) {
            SectionNode root = SectionTreeBuilder.build(doc);
            int n = count(root);
            System.out.println("OPEN_OK sections=" + n);
        }
    }

    static int count(SectionNode r) {
        int c = 0;
        for (var ch : r.getChildren()) {
            if (ch.getHeadingLevel() > 0) c++;
            c += count(ch);
        }
        return c;
    }
}
