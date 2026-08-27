package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DiagNorm3 {
    static java.util.regex.Pattern TOC_NUMERIC = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    public static void main(String[] args) throws Exception {
        String in = args[0];
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(in))) {
            List<IBodyElement> els = doc.getBodyElements();
            int tblCount=0;
            for(int i=0;i<els.size();i++){
                IBodyElement e=els.get(i);
                if(e instanceof XWPFParagraph){
                    XWPFParagraph p=(XWPFParagraph)e;
                    String t=p.getText().trim();
                    boolean toc = TOC_NUMERIC.matcher(t).find();
                    String tag = toc?"TOC":(t.isEmpty()?"(empty)":"P");
                    String head = t.length()>46? t.substring(0,46):t;
                    System.out.println(i+" ["+tag+"] "+head.replace("\n","\\n"));
                } else if(e instanceof XWPFTable){
                    tblCount++;
                    XWPFTable tb=(XWPFTable)e;
                    // print first cell text of each row to detect headings inside tables
                    StringBuilder sb=new StringBuilder();
                    int rc=Math.min(tb.getRows().size(),6);
                    for(int r=0;r<rc;r++){
                        XWPFTableRow row=tb.getRow(r);
                        if(row.getTableCells().isEmpty()) continue;
                        String c=row.getCell(0).getText().trim().replace("\n"," ");
                        sb.append(" | ").append(c.length()>20?c.substring(0,20):c);
                    }
                    System.out.println(i+" [TABLE rows="+tb.getRows().size()+"]"+sb);
                } else {
                    System.out.println(i+" [OTHER "+e.getClass().getSimpleName()+"]");
                }
            }
            System.out.println("TOTAL top-level elements="+els.size()+" tables="+tblCount);
        }
    }
}
