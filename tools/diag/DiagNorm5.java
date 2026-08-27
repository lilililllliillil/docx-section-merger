package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DiagNorm5 {
    public static void main(String[] args) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(args[0]))) {
            List<IBodyElement> els = doc.getBodyElements();
            int max = Math.min(els.size(), Integer.parseInt(args.length > 1 ? args[1] : "60"));
            for (int i = 0; i < max; i++) {
                IBodyElement e = els.get(i);
                if (e instanceof XWPFParagraph) {
                    XWPFParagraph p = (XWPFParagraph) e;
                    String t = p.getText();
                    String sh = p.getCTP() != null && p.getCTP().isSetPPr() && p.getCTP().getPPr().isSetPStyle()
                            ? p.getCTP().getPPr().getPStyle().getVal() : "(none)";
                    System.out.println(i + ":P style=" + sh + " '" + (t==null?"":t.replace("\t","\\t")).substring(0, Math.min((t==null?0:t.length()), 50)) + "'");
                } else if (e instanceof XWPFTable) {
                    System.out.println(i + ":TABLE rows=" + ((XWPFTable) e).getRows().size());
                }
            }
        }
    }
}
