package com.docxmerger.lint;

import com.docxmerger.parser.HeadingDetector;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFStyle;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;

import java.io.FileInputStream;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.regex.Pattern;

/**
 * 纯 Java 跨平台“双重编号”校验器。
 *
 * <p><b>背景：</b>合并后“标题文本写了编号 + 段落样式又自动编号”会叠加成
 * “1.2. 1.2海易办移动端升级”的双重编号（用户反馈的根因）。之前只能在 Windows 上用
 * Word COM（{@code probe_ascii.ps1}，{@code $para.Range.ListFormat.ListString}）查看渲染后的
 * 真实编号来定位风险。本类用 POI 直接从 OOXML 读取等价信号，<b>不依赖 Word、跨平台可用</b>
 * （macOS / Linux 同样能跑），替代上述 Windows-only 探针。</p>
 *
 * <p><b>判定逻辑（与 MergeExecutor 末尾 HeadingNumberingFixer 的修复口径完全一致）：</b></p>
 * <ul>
 *   <li>{@code textNum}：段落文本是否以层级编号开头（如 "3.1.1.2.1"）；</li>
 *   <li>{@code ownNumIdZero}：段落自身 pPr/numPr/numId 是否为 "0"（显式关闭样式自动编号的覆盖）；</li>
 *   <li>双重编号风险：真实标题 且 文本含编号 且 段落级<b>未</b>关闭自动编号（ownNumIdZero=false）；</li>
 *   <li>误伤自动编号：真实标题 且 文本<b>不含</b>编号 却 被写成 numId=0（丢失了应有的样式自动编号）。</li>
 * </ul>
 *
 * <p>另提供 {@link #validate(XWPFDocument)} 供回归测试直接断言 {doubleRisk, wronglyZeroed} 均为 0。</p>
 */
public final class DocxNumberingValidator {

    /** 文本是否以层级编号开头（与 BigFileMergeSpecTest 的双重编号断言口径一致） */
    private static final Pattern TEXT_NUMBER = Pattern.compile("^\\d+(?:\\.\\d+)*\\.?\\s*.*$");

    private DocxNumberingValidator() {}

    /**
     * 校验结果汇总。
     */
    public static final class Report {
        public int doubleRisk = 0;       // 文本含编号但未关闭自动编号（双重编号风险）
        public int wronglyZeroed = 0;    // 文本无编号却被 numId=0（误伤样式自动编号）
        public int keptAutoNumber = 0;   // 文本无编号且保留自动编号（正确）
        public int realHeadings = 0;     // 真实标题总数
        public int textNumbered = 0;     // 文本含编号的真实标题

        @Override
        public String toString() {
            return String.format(
                "realHeadings=%d, textNumbered=%d, doubleRisk=%d, wronglyZeroed=%d, keptAutoNumber=%d",
                realHeadings, textNumbered, doubleRisk, wronglyZeroed, keptAutoNumber);
        }
    }

    /**
     * 对打开的文档做双重编号校验，返回汇总。
     */
    public static Report validate(XWPFDocument doc) {
        Report r = new Report();
        XWPFStyles styles = doc.getStyles();
        for (XWPFParagraph p : doc.getParagraphs()) {
            if (!HeadingDetector.isRealHeading(p)) continue;
            r.realHeadings++;
            String text = p.getText() == null ? "" : p.getText().trim();
            boolean textNum = TEXT_NUMBER.matcher(text).matches();
            boolean ownNumIdZero = isOwnNumIdZero(p.getCTP());
            if (textNum) r.textNumbered++;
            if (textNum) {
                if (!ownNumIdZero) r.doubleRisk++;
                // 文本含编号且已关闭自动编号：正确，无需计数
            } else {
                if (ownNumIdZero) r.wronglyZeroed++;
                else r.keptAutoNumber++;
            }
        }
        return r;
    }

    /**
     * 命令行入口：打印每个相关段落的诊断行 + 汇总。
     * 用法：java -cp ... com.docxmerger.lint.DocxNumberingValidator <file.docx> [maxPara]
     */
    public static void main(String[] args) throws Exception {
        if (args.length < 1) {
            System.out.println("用法: DocxNumberingValidator <file.docx> [maxPara]");
            System.exit(2);
        }
        int maxPara = args.length >= 2 ? Integer.parseInt(args[1]) : 400;
        try (FileInputStream fis = new FileInputStream(args[0]);
             XWPFDocument doc = new XWPFDocument(fis)) {
            XWPFStyles styles = doc.getStyles();
            int i = 0;
            System.out.println("FILE=" + args[0] + "  MAX=" + maxPara);
            for (XWPFParagraph p : doc.getParagraphs()) {
                String text = p.getText() == null ? "" : p.getText();
                boolean textNum = TEXT_NUMBER.matcher(text.trim()).matches();
                String own = ownNumId(p.getCTP());
                String eff = effectiveNumId(p, styles);
                // listEmpty：Word 是否会渲染出自动编号（effectiveNumId 非空且非 "0"）
                boolean listEmpty = (eff == null || "0".equals(eff));
                String listStr = (eff == null) ? "" : eff;
                String snip = snippet(text);
                // 与 probe_ascii.ps1 相同的过滤：文本含编号 / 有自动编号 / 片段较短
                if (textNum || !listEmpty || snip.length() < 24) {
                    System.out.printf("[%d] textNum=%s listEmpty=%s LIST='%s' own='%s' :: %s%n",
                        i, textNum ? "Y" : "N", listEmpty ? "Y" : "N", listStr, own == null ? "" : own, snip);
                    i++;
                }
                if (i >= maxPara) break;
            }
            Report r = validate(doc);
            System.out.println("--- 汇总 ---");
            System.out.println(r);
            if (r.doubleRisk != 0 || r.wronglyZeroed != 0) {
                System.out.println("存在双重编号风险或误伤自动编号，请检查！");
                System.exit(1);
            } else {
                System.out.println("双重编号校验通过 ✅");
            }
        }
    }

    /** 段落自身 pPr/numPr/numId 的值（不含样式链）；无则为 null */
    private static String ownNumId(CTP ctp) {
        if (ctp.isSetPPr() && ctp.getPPr().isSetNumPr() && ctp.getPPr().getNumPr().isSetNumId()) {
            return ctp.getPPr().getNumPr().getNumId().getVal().toString();
        }
        return null;
    }

    /** 段落自身是否显式关闭了自动编号（numId="0"） */
    private static boolean isOwnNumIdZero(CTP ctp) {
        String id = ownNumId(ctp);
        return "0".equals(id);
    }

    /**
     * 解析段落“生效的自动编号 numId”：先看段落自身 pPr，再看样式 basedOn 链。
     * 返回 null 表示无自动编号；"0" 表示显式关闭。
     */
    private static String effectiveNumId(XWPFParagraph p, XWPFStyles styles) {
        String own = ownNumId(p.getCTP());
        if (own != null) return own; // 段落级覆盖优先（含 "0"）
        String cur = p.getStyleID();
        Set<String> seen = new HashSet<>();
        while (cur != null && seen.add(cur)) {
            XWPFStyle st = styles == null ? null : styles.getStyle(cur);
            if (st == null) break;
            CTStyle ct = st.getCTStyle();
            if (ct != null && ct.isSetPPr() && ct.getPPr().isSetNumPr() && ct.getPPr().getNumPr().isSetNumId()) {
                return ct.getPPr().getNumPr().getNumId().getVal().toString();
            }
            // 沿 basedOn 链继续解析（CTStyle.getBasedOn() -> CTString.getVal()）
            cur = (ct != null && ct.isSetBasedOn()) ? ct.getBasedOn().getVal() : null;
        }
        return null;
    }

    /** 截断 + 去除换行的片段（用于诊断打印） */
    private static String snippet(String text) {
        if (text == null) return "";
        String s = text.replaceAll("[\r\f\n]", " ").trim();
        // 仅保留 ASCII 可见字符，避免终端乱码（等价 AsciiSafe）
        StringBuilder sb = new StringBuilder();
        for (char ch : s.toCharArray()) {
            if (ch >= 32 && ch <= 126) sb.append(ch);
            else sb.append('?');
        }
        String out = sb.toString();
        return out.length() > 40 ? out.substring(0, 40) : out;
    }
}
