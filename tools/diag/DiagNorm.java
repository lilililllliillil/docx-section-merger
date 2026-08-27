package diag;
import org.apache.poi.xwpf.usermodel.*;
import java.io.FileInputStream;
import java.util.*;

public class DiagNorm {
    static java.util.regex.Pattern TOC_NUMERIC = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.\\s+(.+?)\\t\\d+\\s*$");
    static java.util.regex.Pattern LEADING_NUM = java.util.regex.Pattern.compile("^(\\d+(?:\\.\\d+)*)\\.?\\s+");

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
            System.out.println("=== TOC titles ("+tocTitles.size()+") ===");
            for(String s:tocTitles) System.out.println("  TOC: "+s);

            // body paragraphs with leading numbers (candidate headings)
            System.out.println("=== Body paragraphs that LOOK like headings (leading number) ===");
            for(int i=0;i<els.size();i++){
                if(tocIdx.contains(i)) continue;
                if(!(els.get(i) instanceof XWPFParagraph)) continue;
                XWPFParagraph p=(XWPFParagraph)els.get(i);
                String t=p.getText().trim();
                if(t.isEmpty()) continue;
                java.util.regex.Matcher m=TOC_NUMERIC.matcher(t);
                if(m.find()) continue; // itself a TOC line
                java.util.regex.Matcher lead=LEADING_NUM.matcher(t);
                if(lead.find()){
                    String bodyTitle = strip(t);
                    String bn = lead.group(1);
                    // check if this bodyTitle matches any TOC title
                    boolean matched=false;
                    for(String tc:tocTitles){ if(norm(tc).equals(norm(bodyTitle))){matched=true;break;} }
                    System.out.println("  ["+(matched?"MATCH":"UNMATCH")+"] body#"+bn+" | '"+bodyTitle+"'");
                }
            }
        }
    }
}
