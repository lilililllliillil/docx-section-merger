package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.*;
import java.util.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

public class DiagStyle {
  public static void main(String[] a) throws Exception {
    XWPFDocument doc = new XWPFDocument(new FileInputStream(a[0]));
    String sub = a.length > 1 ? a[1] : null;
    System.out.println("=== distinct pStyles (paragraph) ===");
    Set<String> ps = new TreeSet<>();
    for (XWPFParagraph p : doc.getParagraphs()) { if (p.getStyle() != null) ps.add(p.getStyle()); }
    for (String s : ps) System.out.println("  styleId=" + s);
    System.out.println("=== numbering definitions (lvlText glyph) ===");
    XWPFNumbering num = doc.getNumbering();
    if (num != null) {
      try {
        java.lang.reflect.Method gm = XWPFNumbering.class.getDeclaredMethod("getCTNumbering");
        gm.setAccessible(true);
        CTNumbering ctn = (CTNumbering) gm.invoke(num);
        for (CTNum ctnum : ctn.getNumList()) {
          System.out.println("  numId=" + ctnum.getNumId());
          // dump each num's xml (we'll grep lvlText from shell)
          System.out.println("  --- numId=" + ctnum.getNumId() + " xml ---");
          System.out.println(ctnum.xmlText().replace("><", ">\n<"));
        }
      } catch (Exception e) { System.out.println("  numbering inspect err: " + e); }
    } else System.out.println("  (no numbering)");
    System.out.println("=== paragraphs containing substring '" + sub + "' ===");
    if (sub != null) for (XWPFParagraph p : doc.getParagraphs()) {
      String t = p.getText();
      if (t != null && t.contains(sub)) {
        CTP ctp = p.getCTP();
        String pStyle = (ctp.isSetPPr() && ctp.getPPr().isSetPStyle()) ? ctp.getPPr().getPStyle().getVal() : "(none)";
        String ol = (ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) ? ctp.getPPr().getOutlineLvl().getVal().toString() : "(none)";
        String numPr = "(none)";
        if (ctp.isSetPPr() && ctp.getPPr().isSetNumPr()) {
          CTNumPr np = ctp.getPPr().getNumPr();
          numPr = "numId=" + (np.isSetNumId() ? np.getNumId().getVal() : "?") + " ilvl=" + (np.isSetIlvl() ? np.getIlvl().getVal() : "?");
        }
        System.out.println("  TEXT='" + (t.trim().length() > 40 ? t.trim().substring(0, 40) : t.trim()) + "' pStyle=" + pStyle + " outlineLvl=" + ol + " numPr=" + numPr);
      }
    }
    doc.close();
  }
}
