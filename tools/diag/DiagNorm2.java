package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DiagNorm2 {
    static java.util.regex.Pattern TOC_NUMERIC = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    static java.util.regex.Pattern LEADING_NUM = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s*");

    static String strip(String t){
        t=t.trim();
        java.util.regex.Matcher n=LEADING_NUM.matcher(t);
        if(n.find()) t=t.substring(n.end());
        return t.trim();
    }
    static String norm(String t){ return t.trim().replaceAll("\\s+"," "); }

    public static void main(String[] args) throws Exception {
        String in = args[0];
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(in))) {
            List<IBodyElement> els = doc.getBodyElements();
            List<String> tocTitles = new ArrayList<>();
            Set<Integer> tocIdx = new HashSet<>();
            for (int i=0;i<els.size();i++){
                if(!(els.get(i) instanceof XWPFParagraph)) continue;
                String t=((XWPFParagraph)els.get(i)).getText().trim();
                java.util.regex.Matcher m=TOC_NUMERIC.matcher(t);
                if(m.find()){ tocTitles.add(m.group(2).trim()); tocIdx.add(i); }
            }
            // collect all body paragraph texts (non-TOC)
            List<String> bodyTexts = new ArrayList<>();
            for(int i=0;i<els.size();i++){
                if(tocIdx.contains(i)) continue;
                if(!(els.get(i) instanceof XWPFParagraph)) continue;
                String t=((XWPFParagraph)els.get(i)).getText().trim();
                if(!t.isEmpty()) bodyTexts.add(t);
            }
            System.out.println("TOC count="+tocTitles.size()+" bodyPara count="+bodyTexts.size());
            for(String tc:tocTitles){
                String ntc=norm(tc);
                boolean exact=false;
                List<String> subs=new ArrayList<>();
                for(String b:bodyTexts){
                    String nb=norm(strip(b));
                    if(nb.equals(ntc)) exact=true;
                    else if(nb.contains(ntc) || ntc.contains(nb) && nb.length()>1) subs.add(b.substring(0,Math.min(b.length(),30)));
                }
                if(!exact){
                    System.out.println("  [NO-EXACT] TOC='"+tc+"'  contains/substr matches="+(subs.isEmpty()?"NONE":subs));
                }
            }
        }
    }
}
