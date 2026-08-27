package diag;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import java.io.FileInputStream;

public class InspectNorm {
    public static void main(String[] args) throws Exception {
        String in = args[0];
        String out = args[1];
        DocxNormalizer.normalize(in, out);
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(out))) {
            SectionTreeBuilder.printTree(doc);
        }
    }
}
