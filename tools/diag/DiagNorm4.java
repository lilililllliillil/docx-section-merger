package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DiagNorm4 {
    static String[] TARGETS = {"设计规范", "设计原则", "总体业务流程设计", "网络拓扑图", "系统部署设计"};

    public static void main(String[] args) throws Exception {
        if (args.length < 1) { System.err.println("usage: DiagNorm4 <doc.docx>"); System.exit(1); }
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(args[0]))) {
            List<IBodyElement> els = doc.getBodyElements();
            System.out.println("TOTAL body elements = " + els.size());
            for (int i = 0; i < els.size(); i++) {
                IBodyElement e = els.get(i);
                if (e instanceof XWPFParagraph) {
                    XWPFParagraph p = (XWPFParagraph) e;
                    String t = p.getText();
                    check(i + ":P", t, p.getStyle());
                } else if (e instanceof XWPFTable) {
                    XWPFTable tbl = (XWPFTable) e;
                    for (int r = 0; r < tbl.getRows().size(); r++) {
                        XWPFTableRow row = tbl.getRow(r);
                        for (int c = 0; c < row.getTableCells().size(); c++) {
                            XWPFTableCell cell = row.getCell(c);
                            for (XWPFParagraph cp : cell.getParagraphs()) {
                                String t = cp.getText();
                                if (t != null && !t.trim().isEmpty()) {
                                    check(i + ":TBL[r" + r + "c" + c + "]", t, cp.getStyle());
                                }
                            }
                        }
                    }
                }
            }
            System.out.println("=== DONE ===");
        }
    }

    static void check(String loc, String text, String style) {
        if (text == null) return;
        String t = text.trim();
        for (String tg : TARGETS) {
            if (t.equals(tg) || t.startsWith(tg) || t.contains(tg)) {
                System.out.println("HIT [" + tg + "] loc=" + loc + " style=" + style
                        + " text='" + t.substring(0, Math.min(t.length(), 40)) + "'");
            }
        }
    }
}
