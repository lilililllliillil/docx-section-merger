package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DumpBody {
    static java.util.regex.Pattern TOC = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    public static void main(String[] args) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(args[0]))) {
            for(IBodyElement e: doc.getBodyElements()){
                if(!(e instanceof XWPFParagraph)) continue;
                XWPFParagraph p=(XWPFParagraph)e;
                String t=p.getText().trim();
                if(t.isEmpty()) continue;
                if(TOC.matcher(t).find()) continue;
                // only print non-heading-ish body text (longer, with chinese punctuation or digits)
                if(t.length()>=8) System.out.println(t.replace("\n"," ").substring(0,Math.min(t.length(),60)));
            }
        }
    }
}
