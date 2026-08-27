package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;

public class DiagRuns {
  public static void main(String[] a) throws Exception {
    XWPFDocument doc = new XWPFDocument(new FileInputStream(a[0]));
    String sub = a.length > 1 ? a[1] : null;
    if (sub != null) for (XWPFParagraph p : doc.getParagraphs()) {
      String t = p.getText();
      if (t != null && t.contains(sub)) {
        CTP ctp = p.getCTP();
        String pStyle = (ctp.isSetPPr() && ctp.getPPr().isSetPStyle()) ? ctp.getPPr().getPStyle().getVal() : "(none)";
        System.out.println("PARA TEXT='" + (t.length() > 30 ? t.substring(0,30) : t) + "' pStyle=" + pStyle);
        for (XWPFRun r : p.getRuns()) {
          String rt = r.getText(0);
          String rStyle = r.getStyle() == null ? "(none)" : r.getStyle();
          System.out.println("   RUN text='" + (rt==null?"":rt.replace("\n","\\n")) + "' rStyle=" + rStyle);
        }
      }
    }
    // scan for glyphs
    int sq=0, ck=0;
    for (XWPFParagraph p : doc.getParagraphs()) {
      String t = p.getText();
      if (t != null) { sq += count(t, '■'); ck += count(t, '✓'); }
    }
    System.out.println("GLYPH counts: square(■)="+sq+" check(✓)="+ck);
    doc.close();
  }
  static int count(String s, char c){ int n=0; for(char x: s.toCharArray()) if(x==c) n++; return n; }
}
