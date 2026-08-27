package com.docxmerger.copier;

import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.normalizer.SourceHeadingNormalizer;
import com.docxmerger.util.IdGenerator;
import com.docxmerger.util.XmlUtils;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDecimalNumber;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTPPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTNumPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyle;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTStyles;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTbl;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.math.BigInteger;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * 元素拷贝器 - 在 XML 级别深拷贝 body 元素并转移所有关联资源
 *
 * 这是整个系统中最核心、最复杂的类。负责：
 * 1. 段落、表格、SDT 等 body 元素的 XML 深拷贝
 * 2. 扫描并转移所有 rId 关系引用（图片、OLE、超链接等）
 * 3. 将拷贝后的元素插入到目标文档的指定位置
 */
public class ElementCopier {
    private static final Logger LOG = LoggerFactory.getLogger(ElementCopier.class);

    /** 调试探针（已停用）：保留空实现以避免改动所有调用点 */
    private static void dbg(String msg) { /* no-op */ }
    private static String dbgPrev(String s) {
        if (s == null) return "";
        s = s.trim().replace("\n", " ").replace("\r", " ");
        return s.length() > 22 ? s.substring(0, 22) : s;
    }

    private final XWPFDocument sourceDoc;
    private final XWPFDocument targetDoc;
    private final RelationshipTransfer relTransfer;
    private final IdGenerator idGenerator;
    private final int levelDelta;
    /**
     * 被插入的“源章节”在源文档中的真实检测层级（由 HeadingDetector 得出，与逐段 detectHeadingLevel 同尺度）。
     * 用于识别“层级错乱的正文小标题”：若某个段落的检测层级比其所属源章节还浅
     * （例如 2.docx 里用 Heading1 标注的约束说明文字，却嵌套在 6 级深层章节内），
     * 它应被当作正文内容降级（outlineLvl=9），而非作为真实子章节被提升为顶层大纲条目，
     * 从而防止合并后“章节数膨胀”。为 0 时（旧调用路径 / 单元测试）关闭该降级判断。
     */
    private final int sourceChapterLevel;
    /** 样式与编号转移器：把源文档被引用的样式/编号定义转移到目标文档并重映射 */
    private final StyleNumberingTransfer styleTransfer;
    /** 文档部件转移器：把源文档被引用的脚注/尾注/批注定义转移到目标文档并重映射 */
    private final DocumentPartsTransfer partsTransfer;

    /**
     * 本次 copy 新插入到目标文档的"真实标题段落"对应的 CTP 列表（按插入顺序）。
     * 供 MergeExecutor 末端"局部重编号"识别哪些章节是合并新插入的，从而只对它们 reroot、
     * 保留目标文档原有章节编号（"保原号"）。仅在 moveElementTo 之后、对已挂入文档的实时
     * liveElement 记录，保证 CTP 身份与后续 SectionTreeBuilder 构建的章节树节点一致。
     */
    private final List<CTP> insertedHeadingCTPs = new ArrayList<>();

    /**
     * 按层级记录“当前插入位置之前、最近一个同级标题所用的样式 ID”。
     * 合并标题据此继承插入点附近目标标题的样式，保证“同一区段内标题视觉一致”
     * （例如插入到 2.x 区段、前一同级标题为 2.1(样式14) 时，新标题 2.2 也用 14；
     * 插入到 1.x 区段则继承 Heading2）。该表在 copy() 开始时按插入点之前的目标标题
     * 初始化，并在拷贝过程中随遇到的同级标题滚动更新。
     */
    private final Map<Integer, String> lastStyleByLevel = new HashMap<>();

    /**
     * 目标文档“层级 -> 标题样式 ID”缓存（按需构建）。
     * 用于解决 WPS/中文模板中 styleId 为任意数字（如 3/4/5/6 对应 heading 1/2/3/4）
     * 而非标准 HeadingN 的问题：不能凭 styleId 数字推断层级，必须按样式的有效大纲级别
     * 或样式名来映射。
     */
    private Map<Integer, String> levelToStyleMap;

    public ElementCopier(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator) {
        this(sourceDoc, targetDoc, idGenerator, 0);
    }

    public ElementCopier(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator, int levelDelta) {
        this(sourceDoc, targetDoc, idGenerator, levelDelta, 0);
    }

    public ElementCopier(XWPFDocument sourceDoc, XWPFDocument targetDoc, IdGenerator idGenerator,
                         int levelDelta, int sourceChapterLevel) {
        this.sourceDoc = sourceDoc;
        this.targetDoc = targetDoc;
        this.idGenerator = idGenerator;
        this.levelDelta = levelDelta;
        this.sourceChapterLevel = sourceChapterLevel;
        this.relTransfer = new RelationshipTransfer(sourceDoc.getPackage(), targetDoc, idGenerator);
        this.styleTransfer = new StyleNumberingTransfer(sourceDoc, targetDoc, idGenerator);
        this.partsTransfer = new DocumentPartsTransfer(sourceDoc, targetDoc, idGenerator);
    }

    /**
     * 拷贝一组 body 元素到目标文档的指定位置
     *
     * @param elements 要拷贝的元素列表
     * @param insertIndex 在目标 body 中的插入位置
     * @return 实际插入的元素数量
     */
    public int copy(List<IBodyElement> elements, int insertIndex) {
        CTBody targetBody = targetDoc.getDocument().getBody();

        // ★ 初始化“层级 -> 当前区段标题样式”映射：扫描插入点之前的目标标题，
        //   记录每个层级“最近一个同级标题所用的样式”。合并标题据此继承插入点
        //   附近目标标题的样式，保证同一区段内标题视觉一致（2.x 区段继承 14/9，
        //   1.x 区段继承 Heading2/Heading3），而不是套用源文档样式或全局最常见的样式。
        initLastStyleByLevelBefore(insertIndex);

        int count = 0;
        // 跟踪最近一个真实章节标题在目标文档中的层级，用于给后续正文小标题套用
        // 目标 Heading(当前层级+1) 样式，使其视觉上与同级标题一致。
        int currentHeadingLevel = 0;

        for (IBodyElement element : elements) {
            try {
                XmlObject xmlElement = getXmlObject(element);
                if (xmlElement == null) {
                    LOG.warn("无法获取元素的 XML 对象，跳过");
                    continue;
                }

                // 1. XML 深拷贝
                XmlObject copied = XmlUtils.deepCopy(xmlElement);

                // 2. 调整标题级别 - 对真实标题校正 outlineLvl / pStyle；
                //    对正文内小标题（伪标题）跳过，后续单独套用目标 Heading 样式但 outlineLvl=9。
                boolean isPseudo = false;
                if (element instanceof XWPFParagraph) {
                    XWPFParagraph para = (XWPFParagraph) element;
                    isPseudo = SourceHeadingNormalizer.isPseudoHeading(para);
                    java.util.Optional<Integer> headingLevelOpt = HeadingDetector.detectHeadingLevel(para);
                    // 层级错乱的正文小标题：其检测层级比所属源章节还浅
                    // （如 2.docx 用 Heading1 标注的约束说明文字，却嵌套在 6 级深层章节内）。
                    // 这类段落不应作为真实子章节被提升为顶层大纲条目，否则合并后章节数会膨胀。
                    // 强制走“伪标题”路径：套用目标 Heading 样式并置 outlineLvl=9（Word 正文文本），
                    // 使其不出现在目录/导航窗格。仅当 sourceChapterLevel>0（合并主流程传入）时启用。
                    if (!isPseudo && headingLevelOpt.isPresent() && sourceChapterLevel > 0
                            && headingLevelOpt.get() < sourceChapterLevel) {
                        isPseudo = true;
                        LOG.debug("浅层正文小标题(层级 {} < 源章节层级 {})按伪标题降级: {}",
                                headingLevelOpt.get(), sourceChapterLevel, para.getText().trim());
                    }
                    if (!isPseudo && headingLevelOpt.isPresent()) {
                        adjustHeadingLevel(copied, headingLevelOpt.get());
                        // 在 moveElementTo 之前从 copied 读取目标层级（moveXml 后 newElement 会失效）
                        int lvl = readOutlineLevel(copied);
                        if (lvl > 0) {
                            currentHeadingLevel = lvl;
                        }
                    }
                }

                // 3. 在目标 body 末尾创建对应类型的新元素并设置内容
                XmlObject newElement = createNewElement(targetBody, element);
                if (newElement == null) {
                    LOG.warn("无法创建新元素，跳过");
                    continue;
                }
                newElement.set(copied);

                // 4. 扫描并转移所有关系引用（对 newElement 操作，避免 copied 变为 disconnected）
                transferRelationships(newElement);

                // 5. 处理书签 ID 冲突（对 newElement 操作）
                reassignBookmarkIds(newElement);

                // 6. 转移源文档被引用的样式/编号定义，并把引用重映射到目标ID
                //    （保证方块/对钩等列表符号与独特样式不丢失；必须在 newElement
                //     已挂入文档后操作，否则 copied 会因 set() 而 disconnected）
                styleTransfer.remapReferences(newElement);

                // 6.5 转移源文档被引用的脚注/尾注/批注定义（及其内部资源）并重映射引用 ID
                partsTransfer.transferReferencedParts(newElement);

                // 7. 移动到指定位置。每次插入后 insertIndex 需要 +1，否则后续元素会插到前面，
                // 导致整个插入段顺序反转（Bug: 正文跑到标题前面）。
                // 注：此处采用"逐元素定位+移动"而非批量 moveXml——XMLBeans 对同一个
                // 参考 cursor 多次 moveXml 会出现落点漂移/异常，故不缓存 cursor 复用。
                int targetPos = insertIndex;
                moveElementTo(targetDoc, newElement, targetPos);
                insertIndex++;

                // ★ 关键：moveXml 之后 newElement 会变成 disconnected 对象（对其修改不会写入文档）。
                //   必须重新获取移动后位于 targetPos 位置的实时元素，再执行 run / 样式级的最终清理，
                //   否则对标题 rPr 的清除、对正文小标题目标样式的套用都会"静默失败"，但文档里什么都不留下。
                XmlObject liveElement = getLiveElementAt(targetBody, targetPos);
                if (liveElement == null) {
                    liveElement = newElement;
                }

                // 8. 对标题段落清除 run 级直接格式化（rPr），确保目标 HeadingN 样式完全控制外观。
                //    必须在 moveElementTo 之后（且对已重新定位的 liveElement）执行：
                //    此前 styleTransfer.remapReferences() 的 XML 往返可能重建 rPr；
                //    而移动后 liveElement 已是挂入文档最终位置的实时对象，此时清理是最终状态。
                //    真实标题：outlineLvl 已由 adjustHeadingLevel 写入，这里按 outlineLvl 对应层级套用
                //    目标文档中该层级标题实际使用的样式 ID（目标文档可能用自定义编号样式如 "14"/"9"，
                //    而非标准 HeadingN），确保视觉与目标同级标题一致。
                //    正文内小标题（伪标题）不走“清 rPr”，而是直接套用目标 Heading(currentHeadingLevel+1)
                //    样式，并设置 outlineLvl=9（Word 正文文本），使其视觉上与同级标题一致但不出现在目录中。
                if (element instanceof XWPFParagraph) {
                    XWPFParagraph para = (XWPFParagraph) element;
                    if (isPseudo) {
                        applyTargetBodyHeadingStyle(liveElement, currentHeadingLevel);
                    } else {
                        java.util.Optional<Integer> hl = HeadingDetector.detectHeadingLevel(para);
                        if (hl.isPresent()) {
                            // 先套目标文档该层级的真实样式 ID，再清 run 级直接格式化
                            applyTargetRealHeadingStyle(liveElement);
                            clearHeadingRunFormatting(liveElement);
                            // 记录该插入标题段落的 CTP（供末端局部重编号识别"新插入子树"）。
                            // liveElement 为 moveXml 后挂入文档的实时对象；为空时退化为 newElement。
                            XmlObject he = liveElement != null ? liveElement : newElement;
                            if (he instanceof CTP) {
                                insertedHeadingCTPs.add((CTP) he);
                            }
                        }
                    }
                }

                count++;

                LOG.debug("成功拷贝元素 #{} ({})", count, element.getClass().getSimpleName());
            } catch (Exception e) {
                LOG.error("拷贝元素失败: {}", e.getMessage(), e);
            }
        }

        LOG.info("共拷贝 {} 个元素到目标文档", count);
        return count;
    }

    /**
     * 返回本次 copy 新插入到目标文档的真实标题段落对应的 CTP 列表（按插入顺序）。
     * 供 MergeExecutor 末端"局部重编号"使用。
     */
    public List<CTP> getInsertedHeadingCTPs() {
        return insertedHeadingCTPs;
    }

    /**
     * 调整段落标题级别 - 保留源文档的视觉样式（不强制改写为标准 HeadingN），
     * 仅校正 outlineLvl 使标题仍可被识别 / 重编号 / 进入目录。
     *
     * 设计要点：
     *  - 合并的核心诉求是“保持源文档原样”。因此插入标题的 pStyle 尽量保持源样式，
     *    仅当“层级发生变化 且 源样式是 HeadingN 命名样式”时，将其拷贝为一个中性 ID
     *    （ID 中不含 heading/标题 关键字），避免 HeadingDetector 仅凭样式名误判层级，
     *    从而依赖 outlineLvl / 文本编号得到正确层级。
     *  - 样式/编号定义通过 StyleNumberingTransfer 在 remapReferences 中转移到目标文档，
     *    因此源文档独特的列表符号（方块/对钩等）与样式不会丢失。
     *
     * @param copied 要修改的段落 XML 对象
     * @param detectedLevel HeadingDetector 检测到的标题级别（用于无法通过样式判断时）
     */
    private void adjustHeadingLevel(XmlObject copied, int detectedLevel) {
        try {
            CTP ctp = (CTP) copied;
            if (!ctp.isSetPPr()) {
                ctp.addNewPPr();
            }
            CTPPr pPr = ctp.getPPr();

            // 解析源段落当前层级
            int currentHeadingLevel = resolveCurrentLevel(ctp, detectedLevel);
            if (currentHeadingLevel < 1) {
                LOG.debug("跳过非标题段落的级别调整");
                return;
            }

            int newLevel = currentHeadingLevel + levelDelta;
            if (newLevel < 1) newLevel = 1;
            if (newLevel > 9) newLevel = 9;

            // ★ 关键：先无条件写入 outlineLvl（标题层级的最可信信号）。
            //   即使后续样式转移（StyleNumberingTransfer）因源/目标文档缺少样式表而失败，
            //   层级也已正确落盘，HeadingDetector 与重编号器据此得到正确层级。
            //   （修复：原顺序下 copyToNeutralStyle 对无样式表的文档抛 NPE，被外层捕获后
            //    整个层级调整被静默跳过，导致 同级/跨层 合并的标题层级完全不变。）
            CTDecimalNumber outlineLvl;
            if (pPr.isSetOutlineLvl()) {
                outlineLvl = pPr.getOutlineLvl();
            } else {
                outlineLvl = pPr.addNewOutlineLvl();
            }
            outlineLvl.setVal(BigInteger.valueOf(newLevel - 1));
            dbg("ADJUST text=" + dbgPrev(getParagraphText(ctp)) + " curLevel=" + currentHeadingLevel
                    + " delta=" + levelDelta + " newLevel=" + newLevel + " outline=" + (newLevel - 1));

            // ★ pStyle 不再在此设置，原因：
            //   1. 目标文档可能使用自定义样式 ID（如 "14"/"9"）作为标题样式，而非标准 HeadingN；
            //   2. styleTransfer.remapReferences() 可能把此处设置的 pStyle 误当作源样式引用并重映射；
            //   3. copy() 主循环在 moveElementTo 之后会对 liveElement 调用 applyTargetRealHeadingStyle()，
            //      根据目标文档真实标题的 outlineLvl 统计得到正确的样式 ID并写入，此时 remapReferences 已结束，
            //      不会被覆盖。因此这里只负责写入 outlineLvl（重编号与 TOC 的关键信号）。
            LOG.debug("标题级别调整: {} -> {} (delta={})", currentHeadingLevel, newLevel, levelDelta);

        } catch (Exception e) {
            LOG.warn("调整标题级别失败: {}", e.getMessage(), e);
        }
    }

    /** 解析段落当前标题层级（仅认 HeadingN 命名样式 / outlineLvl / 文本编号推断） */
    private int resolveCurrentLevel(CTP ctp, int detectedLevel) {
        int level = -1;
        CTPPr pPr = ctp.getPPr();
        if (pPr != null && pPr.isSetPStyle()) {
            String v = pPr.getPStyle().getVal();
            if (v != null) {
                String lower = v.toLowerCase();
                // 仅当样式是标准 HeadingN 命名样式时才按样式名取层级；
                // 不要把任意纯数字样式 ID（如 "4"）当作层级——那只是样式编号，
                // 与真实层级无关（已被 HeadingDetector 收紧，这里保持一致）。
                if (lower.startsWith("heading")) {
                    try {
                        level = Integer.parseInt(v.replaceAll("(?i)heading", ""));
                    } catch (NumberFormatException ignored) {}
                }
            }
        }
        if (level < 0 && pPr != null && pPr.isSetOutlineLvl()) {
            long ov = pPr.getOutlineLvl().getVal().longValue();
            level = (int) ov + 1;
        }
        if (level < 0 && detectedLevel >= 1 && detectedLevel <= 9) {
            level = detectedLevel;
        }
        return level;
    }


    /**
     * 清除段落中所有 run 的直接格式化（w:rPr），使段落完全由 pStyle 控制视觉外观。
     * 合并插入的标题需要采用目标文档的 HeadingN 样式，若 run 上残留源文档的字体/颜色/粗细
     * 等直接格式化，会覆盖段落样式属性，导致同级标题视觉不一致。
     *
     * @param ctp 段落 CTP 对象（必须是已挂入目标文档的最终副本）
     */
    private void clearRunDirectFormatting(CTP ctp) {
        try {
            for (var run : ctp.getRList()) {
                if (run.isSetRPr()) {
                    run.unsetRPr();
                }
            }
        } catch (Exception e) {
            LOG.debug("清除 run 直接格式化时异常（非致命）: {}", e.getMessage());
        }
    }

    /**
     * 清除已挂入文档的标题段落的 run 直接格式化（接受 XmlObject 类型，
     * 用于 copy() 主循环中 moveElementTo 之后的最终清理）。
     */
    private void clearHeadingRunFormatting(XmlObject element) {
        try {
            if (element instanceof CTP) {
                clearRunDirectFormatting((CTP) element);
            }
        } catch (Exception e) {
            LOG.debug("清除标题 run 格式化时异常（非致命）: {}", e.getMessage());
        }
    }

    /**
     * 对正文内小标题（伪标题）套用目标文档的 HeadingN 样式，但保持 outlineLvl=9
     * （Word 中的“正文文本”），从而让其视觉上与目标同级标题一致，同时不出现在目录/导航中。
     *
     * @param element        已挂入目标文档的段落 CTP
     * @param parentLevel    当前所在章节的真实标题层级（如 2），将套用 Heading(parentLevel+1)
     */
    private void applyTargetBodyHeadingStyle(XmlObject element, int parentLevel) {
        if (!(element instanceof CTP)) {
            LOG.debug("applyTargetBodyHeadingStyle 跳过: elementType={}",
                    element == null ? "null" : element.getClass().getSimpleName());
            return;
        }
        try {
            CTP ctp = (CTP) element;
            if (!ctp.isSetPPr()) {
                ctp.addNewPPr();
            }
            CTPPr pPr = ctp.getPPr();

            // 前驱真实标题层级未知时回退到 1，避免 styleLevel 越界；
            // 无论如何都显式置 outlineLvl=9，保证不进入目录/导航（核心诉求）。
            int styleLevel = Math.min(Math.max(parentLevel, 1) + 1, 9);
            String targetStyle = resolveStyleForLevel(styleLevel);

            // 套用目标 HeadingN 段落样式
            if (pPr.isSetPStyle()) {
                pPr.getPStyle().setVal(targetStyle);
            } else {
                pPr.addNewPStyle().setVal(targetStyle);
            }

            // 显式设置 outlineLvl=9：覆盖 HeadingN 样式自带的大纲级别，
            // 让 Word 把此段落视为“正文文本”，从而不出现在目录和导航窗格。
            CTDecimalNumber outlineLvl = pPr.isSetOutlineLvl()
                    ? pPr.getOutlineLvl() : pPr.addNewOutlineLvl();
            outlineLvl.setVal(BigInteger.valueOf(9));

            // 关闭可能从 HeadingN 样式继承来的自动编号，避免与正文小标题原有文本编号叠加。
            try {
                CTNumPr numPr = pPr.isSetNumPr() ? pPr.getNumPr() : pPr.addNewNumPr();
                CTDecimalNumber numId = numPr.isSetNumId()
                        ? numPr.getNumId() : numPr.addNewNumId();
                numId.setVal(BigInteger.valueOf(0));
            } catch (Exception numEx) {
                LOG.debug("关闭正文小标题自动编号失败（非致命）: {}", numEx.getMessage());
            }

            // 清除 run 级直接格式化，让目标 HeadingN 样式完全控制视觉外观
            clearRunDirectFormatting(ctp);

            LOG.debug("正文小标题套用目标样式: Heading{} (styleId={}), outlineLvl=9", styleLevel, targetStyle);
        } catch (Exception e) {
            LOG.warn("应用正文小标题目标样式失败: {}", e.getMessage(), e);
        }
    }

    /**
     * 解析指定层级标题应使用的样式 ID：取“插入点之前最近一个同级标题”所用的样式
     * （由 initLastStyleByLevelBefore 初始化、并在 copy 过程中随遇到的同级标题滚动更新），
     * 保证合并标题与目标区段内相邻标题视觉一致；若无记录则回退到目标文档中“实际存在”的、
     * 层级最接近的标题样式（目标文档可能根本未定义标准 HeadingN，此时引用不存在的样式
     * 会导致该段落渲染成正文，正是早期“还是正文样式”的根因）。
     */
    private String resolveStyleForLevel(int level) {
        if (level < 1) level = 1;
        if (level > 9) level = 9;
        // 1) 标准 HeadingN / 标题N：用户明确要求合并后的标题使用真正的“标题 N”样式
        //    （而非目标文档可能用于章节的 toc N 目录样式）。4.docx 同时存在 toc N（实际章节）
        //    与 HeadingN（并行、带 outlineLvl），此处优先返回 HeadingN，保证插入标题与
        //    用户期望的“标题2/标题3”一致，而不是套上目录样式。
        String standard = findStandardHeadingStyleId(level);
        if (standard != null) {
            return standard;
        }
        // 2) 插入点之前最近一个同级标题所用的样式（区段视觉一致），但排除目录(toc)样式——
        //    用户期望合并标题使用真正的“标题 N”，故目录样式不继承。
        String inherited = lastStyleByLevel.get(level);
        if (inherited != null && !inherited.isEmpty() && styleExists(inherited) && !isTocStyle(inherited)) {
            return inherited;
        }
        // 3) 目标文档中“实际被使用”的、层级最接近 level-1 的标题样式：
        //    用 headingLevelOf 判定层级，能正确命中“用 toc N 当章节标题、HeadingN 仅并行存在”
        //    的模板；标准 Word 文档中真实标题用 HeadingN，同样命中。作为无标准 HeadingN 时
        //    的兜底（此时沿用目标真实标题样式以保证视觉一致）。
        String used = findExistingHeadingStyle(level);
        if (used != null) {
            return used;
        }
        return "Heading" + level;
    }

    /** 目标文档样式表中是否存在该样式 ID */
    private boolean styleExists(String sid) {
        try {
            return targetDoc.getStyles() != null && targetDoc.getStyles().getStyle(sid) != null;
        } catch (Exception e) {
            return false;
        }
    }

    /** 判断样式 ID 是否对应目录/TOC 样式（名称含 toc/目录，或 ID 以 toc 开头） */
    private boolean isTocStyle(String styleId) {
        if (styleId == null || styleId.isEmpty()) return false;
        String lowerId = styleId.toLowerCase();
        if (lowerId.startsWith("toc")) return true;
        try {
            XWPFStyle style = targetDoc.getStyles().getStyle(styleId);
            if (style != null) {
                String name = style.getName();
                if (name != null) {
                    String lower = name.toLowerCase();
                    if (lower.contains("toc") || lower.contains("目录")) return true;
                }
            }
        } catch (Exception ignored) {}
        return false;
    }

    /**
     * 查找指定层级应使用的目标标题样式 ID。
     *
     * <p>核心修正：不再把任意数字 styleId（如 "2"、"3"）直接当作对应层级的标题样式。
     * WPS/中文模板常见 styleId 为任意数字（如 3/4/5/6 对应 heading 1/2/3/4），
     * 若按原逻辑 "level=2 -> styleId=2" 会命中 Title/Normal 等非标题样式，
     * 导致合并后的标题层级正确但样式错误，进而在导航窗格中出现多余的“章”。</p>
     *
     * <p>查找顺序：</p>
     * <ol>
     *   <li>按样式的有效大纲级别（effectiveOutlineLevel）精确匹配 level-1 的样式；</li>
     *   <li>按样式名匹配 "heading N" / "标题 N"（兼容 WPS 重命名）；</li>
     *   <li>回退标准 styleId "HeadingN" / "标题N"，但验证其确实为标题样式。</li>
     * </ol>
     */
    private String findStandardHeadingStyleId(int level) {
        try {
            // 1) 优先使用按有效大纲级别/样式名建立的层级映射
            String mapped = findStyleForLevel(level);
            if (mapped != null) return mapped;

            XWPFStyles styles = targetDoc.getStyles();
            if (styles == null) return null;

            // 2) 标准 styleId 候选，但必须验证其真实层级
            for (String cand : new String[]{"Heading" + level, "标题" + level}) {
                XWPFStyle st = styles.getStyle(cand);
                if (st != null && getStyleLevel(st) == level) {
                    return cand;
                }
            }
        } catch (Exception e) {
            LOG.debug("查找标准标题样式失败（非致命）: {}", e.getMessage());
        }
        return null;
    }

    /**
     * 获取样式的真实标题层级（1-9）。
     * 优先按有效大纲级别（outlineLvl / basedOn 链），其次按样式名 "heading N"/"标题 N"。
     * 非标题样式返回 -1。
     */
    private int getStyleLevel(XWPFStyle style) {
        return getStyleLevel(style == null ? null : style.getCTStyle());
    }

    /**
     * 与 {@link #getStyleLevel(XWPFStyle)} 逻辑一致，但直接基于 CTStyle，
     * 以便遍历目标文档全部样式定义（XWPFStyles 无 getStyleList()）。
     */
    private int getStyleLevel(CTStyle ct) {
        if (ct == null) return -1;
        if (ct.isSetPPr() && ct.getPPr().isSetOutlineLvl()) {
            long v = ct.getPPr().getOutlineLvl().getVal().longValue();
            if (v >= 0 && v < 9) return (int) v + 1;
        }
        // 按名称匹配
        String name = ct.isSetName() ? ct.getName().getVal() : null;
        if (name != null) {
            String lower = name.toLowerCase().trim();
            Matcher m = Pattern.compile("heading\\s*(\\d)").matcher(lower);
            if (m.find()) {
                int lvl = Integer.parseInt(m.group(1));
                if (lvl >= 1 && lvl <= 9) return lvl;
            }
            if (lower.contains("标题")) {
                String digits = lower.replaceAll("[^\\d]", "");
                if (!digits.isEmpty()) {
                    int lvl = Integer.parseInt(digits);
                    if (lvl >= 1 && lvl <= 9) return lvl;
                }
            }
            // "toc 1"~"toc 9" / "目录 1"（中文模板把 toc N 当作真实标题样式）
            Matcher tocM = Pattern.compile("(?:toc|目录)\\s*(\\d)").matcher(lower);
            if (tocM.find()) {
                int lvl = Integer.parseInt(tocM.group(1));
                if (lvl >= 1 && lvl <= 9) return lvl;
            }
        }
        return -1;
    }

    /**
     * 构建并缓存目标文档的“层级 -> 标题样式 ID”映射。
     * 仅对真实标题样式（effectiveOutlineLevel 0-8 或名称匹配 heading N/标题 N）建立映射，
     * 排除目录/TOC 样式与 Normal/正文样式。
     */
    private String findStyleForLevel(int level) {
        if (level < 1 || level > 9) return null;
        if (levelToStyleMap == null) {
            levelToStyleMap = new HashMap<>();
            try {
                CTStyles ctStyles = targetDoc.getStyle();
                if (ctStyles == null) return null;
                for (CTStyle ct : ctStyles.getStyleList()) {
                    String sid = ct.getStyleId();
                    if (sid == null || isTocStyle(sid)) continue;
                    int lvl = getStyleLevel(ct);
                    if (lvl >= 1 && lvl <= 9 && !levelToStyleMap.containsKey(lvl)) {
                        levelToStyleMap.put(lvl, sid);
                    }
                }
            } catch (Exception e) {
                LOG.debug("构建层级样式映射失败（非致命）: {}", e.getMessage());
            }
        }
        return levelToStyleMap.get(level);
    }

    /**
     * 在目标文档中查找“实际被使用”的标题样式，按层级接近度排序：
     * 用 {@link #headingLevelOf} 判定每个被使用样式的真实层级（识别 toc N 真实标题样式，
     * 并排除目录条目 / 自动 TOC 字段样式），挑选层级最接近 level-1 的标题样式。
     * 这样 4.docx 这类“用 toc N 当章节标题、HeadingN 仅并行存在”的模板能正确套上 toc N；
     * 标准 Word 文档中真实标题用 HeadingN，同样命中。都找不到则返回 null，交由
     * resolveStyleForLevel 回退到 findStandardHeadingStyleId。
     */
    private String findExistingHeadingStyle(int level) {
        try {
            XWPFStyles styles = targetDoc.getStyles();
            if (styles == null) return null;

            // 收集目标文档所有“被段落实际使用”的样式 ID，
            // 用 headingLevelOf（含 toc N 识别 + 目录条目排除）判定其真实层级，
            // 挑选层级最接近 level-1 的标题样式。
            Set<String> seen = new HashSet<>();
            int target = level - 1;
            int bestDiff = Integer.MAX_VALUE;
            String best = null;
            for (XWPFParagraph p : targetDoc.getParagraphs()) {
                String sid = p.getStyle();
                if (sid == null || sid.isEmpty() || !seen.add(sid)) continue;
                if (!styleExists(sid)) continue;
                java.util.Optional<Integer> lvl = headingLevelOf(p.getCTP());
                if (!lvl.isPresent()) continue;
                int eff = lvl.get() - 1; // 0-based outline
                int diff = Math.abs(eff - target);
                if (diff < bestDiff) {
                    bestDiff = diff;
                    best = sid;
                }
            }
            if (best != null) return best;
        } catch (Exception e) {
            LOG.debug("查找目标标题样式失败（非致命）: {}", e.getMessage());
        }
        return null;
    }

    /**
     * 在 copy() 开始时，扫描插入点（insertIndex）之前的目标标题，初始化 lastStyleByLevel：
     * 记录每个层级“最近一个同级标题所用的样式 ID”。
     *
     * 关键设计 —— 逆序（从插入点向前）扫描，取“每个层级最先命中（即最近）的那个标题”的样式：
     *  - 这样合并标题会继承插入点所在区段、紧邻前方的同级目标标题样式，区段视觉一致。
     *    插入到 1.x 区段、前方最近同级为 1.2(样式="heading 2") 时，新标题继承 heading 2。
     *  - 必须逆序而不是正序取“最后一个”，否则会被更早插入的、位于其它区段的源标题污染
     *    （如 1.x 区段先插入的源 styling 会盖掉 2.x 区段的真实目标样式）。
     *  - 若最近同级标题使用的是“目录样式”(toc 2 / 目录 2)，则**不继承**该目录样式，
     *    因为用户期望合并后的标题使用真正的“标题 N”样式；此时 resolveStyleForLevel
     *    会回退到 findStandardHeadingStyleId，查找目标文档中的 HeadingN / 标题N。
     *
     * 层级判定用 HeadingDetector（而非基于 basedOn 链的 effectiveOutlineLevel）：
     * 目标文档的真实章节标题可能使用“目录样式”(如 styleId=14 名为 "toc 2"、styleId=9 名为 "toc 3")，
     * 它们 basedOn Normal、自身无 outlineLvl，effectiveOutlineLevel 解析为 -1，无法用层级匹配；
     * 但其文本编号("2.1"/"2.1.2")可被 HeadingDetector 正确识别为 level 2/3，故改用它来对齐层级。
     */
    private void initLastStyleByLevelBefore(int insertIndex) {
        try {
            CTBody body = targetDoc.getDocument().getBody();
            // 1) 先按 CTBody 子节点顺序(p/tbl 索引，与 moveElementTo 一致)收集插入点之前的段落
            List<CTP> before = new ArrayList<>();
            XmlCursor cursor = body.newCursor();
            try {
                if (cursor.toFirstChild()) {
                    int idx = 0;
                    do {
                        String local = cursor.getName().getLocalPart();
                        if (!"p".equals(local) && !"tbl".equals(local)) continue;
                        if (idx >= insertIndex) break;
                        if ("p".equals(local)) {
                            before.add((CTP) cursor.getObject());
                        }
                        idx++;
                    } while (cursor.toNextSibling());
                }
            } finally {
                cursor.dispose();
            }

            // 2) 逆序扫描：每个层级首次命中即“插入点之前最近一个同级标题”
            for (int i = before.size() - 1; i >= 0; i--) {
                try {
                    java.util.Optional<Integer> lvl = headingLevelOf(before.get(i));
                    if (lvl.isPresent()) {
                        int level = lvl.get();
                        if (!lastStyleByLevel.containsKey(level)) {
                            CTP ctp = before.get(i);
                            String sid = ctp.isSetPPr() && ctp.getPPr().isSetPStyle()
                                    ? ctp.getPPr().getPStyle().getVal() : null;
                            if (sid != null && !sid.isEmpty() && styleExists(sid)) {
                                lastStyleByLevel.put(level, sid);
                                LOG.debug("[INIT-SCAN] 层级 {} 继承最近同级标题样式 '{}' (text='{}')",
                                        level, sid, getParagraphText(ctp));
                            }
                        }
                    }
                } catch (Exception ignored) {
                    // 单个段落检测失败不影响整体
                }
            }
        } catch (Exception e) {
            LOG.debug("初始化层级-样式映射失败: {}", e.getMessage());
        }
    }

    /**
     * 解析样式“有效大纲级别”：
     * 先查样式自身 pPr/outlineLvl；若未定义则沿 basedOn 链向上查找（防止基于基础标题样式的
     * 自定义标题样式丢失层级信息）。返回 0-8（对应 Heading1-9），无则 -1。
     */
    private int effectiveOutlineLevel(XWPFStyles styles, String styleId, Set<String> visited) {
        if (styles == null || styleId == null || styleId.isEmpty() || visited.contains(styleId)) {
            return -1;
        }
        visited.add(styleId);
        XWPFStyle style = styles.getStyle(styleId);
        if (style == null) return -1;
        CTStyle ct = style.getCTStyle();
        if (ct != null && ct.isSetPPr() && ct.getPPr().isSetOutlineLvl()) {
            return ct.getPPr().getOutlineLvl().getVal().intValue();
        }
        if (ct != null && ct.isSetBasedOn()) {
            String base = ct.getBasedOn().getVal();
            int baseLvl = effectiveOutlineLevel(styles, base, visited);
            if (baseLvl >= 0) return baseLvl;
        }
        return -1;
    }

    private static String getParagraphText(CTP ctp) {
        try {
            StringBuilder sb = new StringBuilder();
            for (var r : ctp.getRList()) {
                for (var t : r.getTList()) {
                    sb.append(t.getStringValue());
                }
            }
            return sb.toString();
        } catch (Exception e) {
            return "";
        }
    }

    /**
     * 轻量标题层级判定（用于初始化“最近同级标题”映射时扫描目标文档已有段落）。
     * 不构造 XWPFParagraph（避免把已有 CTP 重新注册进活动文档造成损坏），直接基于 CTP：
     *  1) 优先用段落级 outlineLvl（最可信）；
     *  2) 其次查样式定义的有效大纲级别 / 样式名（处理 WPS 模板只在样式里设 outlineLvl 的情况）；
     *  3) 再用文本编号("2.1."/"2.1.2.")段数推断层级；
     *  4) 跳过正文文本(outlineLvl>=9)与目录条目。
     * 这样即使目标文档的真实章节标题使用“目录样式”(styleId=14/"toc 2"、无 outlineLvl)，
     * 也能凭文本编号正确识别其层级，从而让合并标题继承到正确的目标样式。
     */
    private java.util.Optional<Integer> headingLevelOf(CTP ctp) {
        // 1) 段落级 outlineLvl
        if (ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
            long v = ctp.getPPr().getOutlineLvl().getVal().longValue();
            if (v >= 9) return java.util.Optional.empty();
            if (v >= 0 && v < 9) return java.util.Optional.of((int) v + 1);
        }

        String sid = ctp.isSetPPr() && ctp.getPPr().isSetPStyle()
                ? ctp.getPPr().getPStyle().getVal() : null;
        String text = getParagraphText(ctp).trim();

        // 目录条目（手动目录含尾随页码 / 自动目录含字段码）不算标题，
        // 否则会被误建成章节树节点、导致 findByNumber 命中错误位置、章节数暴涨。
        if (!text.isEmpty() && isTocEntryText(text)) {
            return java.util.Optional.empty();
        }

        // 2) 样式级有效大纲级别或名称（含 toc N 真实标题样式）
        if (sid != null && !sid.isEmpty()) {
            try {
                XWPFStyles styles = targetDoc.getStyles();
                if (styles != null) {
                    XWPFStyle style = styles.getStyle(sid);
                    if (style != null) {
                        int lvl = getStyleLevel(style);
                        if (lvl >= 1 && lvl <= 9) {
                            return java.util.Optional.of(lvl);
                        }
                    }
                }
            } catch (Exception ignored) {
            }
        }

        // 3) 文本编号推断
        if (!text.isEmpty()) {
            java.util.regex.Matcher m = java.util.regex.Pattern
                    .compile("^(\\d+(?:\\.\\d+)*)\\.\\s+").matcher(text);
            if (m.find()) {
                int level = m.group(1).split("\\.").length;
                if (level >= 1 && level <= 9) return java.util.Optional.of(level);
            }
        }
        return java.util.Optional.empty();
    }

    /** 粗略判断一段文本是否像目录条目（点前导符+页码 / 制表符+页码 / 尾随页码） */
    private static boolean isTocEntryText(String text) {
        // 1) 点前导符 + 页码： "1.1 引言..........4"
        if (text.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+?\\.{3,}\\d+$")) return true;
        // 2) 制表符分隔的页码： "1.1 引言\t4"
        if (text.contains("\t")) {
            String[] parts = text.split("\t");
            String last = parts[parts.length - 1].trim();
            if (last.matches("\\d+")) return true;
        }
        // 3) 空白 + 页码： "1.1 引言 4"
        if (text.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+[\\s\\t]+\\d+$")) return true;
        // 4) 无分隔符尾随页码的手动目录条目（中文模板常见）：
        //    "3.1. 设计原则63"、"2.1.1. 项目背景8" —— 编号 + 标题 + 直接相连的页码数字；
        //    "第一章 引言4"、"第二章 任务综述5" —— 中文章节名 + 直接相连的页码数字。
        //    真实章节标题不会以纯数字页码结尾（如 "3.1 设计原则"），故借此区分。
        if (text.matches("^\\d+(?:\\.\\d+)*\\.\\s+.+\\d{1,4}$")) return true;
        if (text.matches("^第[一二三四五六七八九十百零]+章\\s+.+\\d{1,4}$")) return true;
        return false;
    }

    /**
     * 对真实标题段落套用“插入点之前最近一个同级标题”所用的目标样式 ID
     * （由 initLastStyleByLevelBefore 初始化、并在拷贝过程中随遇到的同级标题滚动更新），
     * 保证合并标题与目标区段内相邻标题视觉一致。必须在 moveElementTo 之后对 liveElement
     * 调用，避免被 styleTransfer.remapReferences 重映射或覆盖。套用后更新 lastStyleByLevel，
     * 使后续同级标题继承本标题的样式。
     */
    private void applyTargetRealHeadingStyle(XmlObject element) {
        try {
            if (!(element instanceof CTP)) {
                return;
            }
            CTP ctp = (CTP) element;
            if (!ctp.isSetPPr() || !ctp.getPPr().isSetOutlineLvl()) {
                dbg("APPLY-SKIP no-outline text=" + dbgPrev(getParagraphText(ctp)));
                return;
            }
            long val = ctp.getPPr().getOutlineLvl().getVal().longValue();
            if (val < 0 || val >= 9) {
                return;
            }
            int level = (int) val + 1;
            String targetStyle = resolveStyleForLevel(level);
            CTPPr pPr = ctp.getPPr();
            if (pPr.isSetPStyle()) {
                pPr.getPStyle().setVal(targetStyle);
            } else {
                pPr.addNewPStyle().setVal(targetStyle);
            }
            // 滚动更新：后续同级标题继承本标题样式（区段视觉一致）
            lastStyleByLevel.put(level, targetStyle);
            String prev = ctp.isSetPPr() && ctp.getPPr().isSetPStyle() ? ctp.getPPr().getPStyle().getVal() : "?";
            dbg("APPLY level=" + level + " setStyle=" + targetStyle + " prevStyle=" + prev
                    + " text=" + getParagraphText(ctp).trim().replace("\n"," ").substring(0, Math.min(24, getParagraphText(ctp).trim().length())));
            LOG.debug("真实标题套用目标样式: level={}, styleId={}", level, targetStyle);
        } catch (Exception e) {
            LOG.debug("真实标题套用目标样式失败（非致命）: {}", e.getMessage());
        }
    }

    /**
     * 从已写入目标文档的段落中读取 outlineLvl 推导出标题层级（1-9）。
     * 用于 copy() 过程中跟踪当前真实标题层级。
     */
    private int readOutlineLevel(XmlObject element) {
        try {
            if (element instanceof CTP) {
                CTP ctp = (CTP) element;
                if (ctp.isSetPPr() && ctp.getPPr().isSetOutlineLvl()) {
                    long val = ctp.getPPr().getOutlineLvl().getVal().longValue();
                    if (val >= 0 && val < 9) {
                        return (int) val + 1;
                    }
                }
            }
        } catch (Exception ignored) {
        }
        return 0;
    }

    /**
     * 根据元素类型在目标 body 末尾创建新元素
     */
    private XmlObject createNewElement(CTBody body, IBodyElement element) {
        if (element instanceof XWPFParagraph) {
            return body.addNewP();
        } else if (element instanceof XWPFTable) {
            return body.addNewTbl();
        } else {
            LOG.warn("不支持的元素类型: {}", element.getClass().getName());
            return null;
        }
    }

    /**
     * 将 body 中的元素移动到指定位置
     * 直接通过 CTBody XML 子元素索引定位参考元素，
     * 避免 bodyElements 列表在 moveXml 后未同步的问题。
     * 注：每个元素独立遍历定位并移动，不缓存/复用参考 cursor——
     * XMLBeans 对同一个参考 cursor 多次 moveXml 会出现落点漂移/异常。
     */
    private void moveElementTo(XWPFDocument doc, XmlObject newElement, int insertIndex) {
        CTBody targetBody = doc.getDocument().getBody();
        XmlCursor targetCursor = targetBody.newCursor();
        XmlCursor srcCursor = null;
        try {
            if (!targetCursor.toFirstChild()) {
                return;
            }

            // 直接遍历 CTBody 的 XML 子元素，按 <w:p> 和 <w:tbl> 顺序计数
            // 跳过非段落/表格的元素（如 sectPr）
            int currentIndex = 0;
            boolean found = false;
            do {
                javax.xml.namespace.QName qName = targetCursor.getName();
                if (qName != null) {
                    String localName = qName.getLocalPart();
                    if ("p".equals(localName) || "tbl".equals(localName)) {
                        if (currentIndex == insertIndex) {
                            found = true;
                            break;
                        }
                        currentIndex++;
                    }
                }
            } while (targetCursor.toNextSibling());

            if (!found) {
                // insertIndex 超出范围，不需要移动（已经在末尾）
                return;
            }

            // 将新元素移动到参考元素之前
            srcCursor = newElement.newCursor();
            srcCursor.moveXml(targetCursor);
        } finally {
            if (targetCursor != null) targetCursor.dispose();
            if (srcCursor != null) srcCursor.dispose();
        }
    }

    /**
     * 重新获取已挂入目标文档、位于指定 p/tbl 顺序索引处的实时 XmlObject。
     *
     * moveElementTo 内部通过 moveXml 把元素内容移动到目标位置，但移动后传入的
     * newElement 会变为 disconnected 对象（再修改它不会写回文档）。本方法按与
     * moveElementTo 相同的“跳过 sectPr 等非 p/tbl 子元素”的计数规则，定位到刚
     * 插入的元素并返回其实时对象，供 step 8 的最终清理/样式套用使用。
     *
     * @param body   目标文档的 CTBody
     * @param index  p/tbl 子元素顺序索引（与 moveElementTo 的 insertIndex 一致）
     * @return 位于该位置的实时 CTP / CTTbl，若越界或不存在则返回 null
     */
    private XmlObject getLiveElementAt(CTBody body, int index) {
        XmlCursor cursor = body.newCursor();
        try {
            if (!cursor.toFirstChild()) {
                return null;
            }
            int currentIndex = 0;
            do {
                javax.xml.namespace.QName qName = cursor.getName();
                if (qName != null) {
                    String localName = qName.getLocalPart();
                    if ("p".equals(localName) || "tbl".equals(localName)) {
                        if (currentIndex == index) {
                            return cursor.getObject();
                        }
                        currentIndex++;
                    }
                }
            } while (cursor.toNextSibling());
        } finally {
            cursor.dispose();
        }
        return null;
    }

    /**
     * 获取 body 元素对应的底层 XmlObject
     */
    private XmlObject getXmlObject(IBodyElement element) {
        if (element instanceof XWPFParagraph) {
            return ((XWPFParagraph) element).getCTP();
        } else if (element instanceof XWPFTable) {
            return ((XWPFTable) element).getCTTbl();
        } else {
            // 对于 XWPFSDT 和其他类型，通过反射获取底层 XML 对象
            // 尝试常见的 getter 方法名
            String[] methodNames = {"getCTCSdt", "getCTP", "getCTTbl", "getCTObject"};
            for (String methodName : methodNames) {
                try {
                    java.lang.reflect.Method method = element.getClass().getDeclaredMethod(methodName);
                    method.setAccessible(true);
                    Object result = method.invoke(element);
                    if (result instanceof XmlObject) {
                        return (XmlObject) result;
                    }
                } catch (NoSuchMethodException ignored) {
                    // 方法不存在，尝试下一个
                } catch (Exception e) {
                    LOG.debug("调用 {} 失败: {}", methodName, e.getMessage());
                }
            }

            // 最后尝试：遍历所有方法找到返回 XmlObject 子类的无参方法
            try {
                for (java.lang.reflect.Method m : element.getClass().getMethods()) {
                    if (m.getParameterCount() == 0
                        && XmlObject.class.isAssignableFrom(m.getReturnType())
                        && !m.getName().equals("copy")
                        && !m.getName().equals("newCursor")) {
                        Object result = m.invoke(element);
                        if (result instanceof XmlObject) {
                            return (XmlObject) result;
                        }
                    }
                }
            } catch (Exception e) {
                LOG.debug("反射查找 XML 对象失败: {}", e.getMessage());
            }

            LOG.warn("无法获取元素的底层 XML 对象: {}", element.getClass().getName());
            return null;
        }
    }

    /**
     * 扫描拷贝的元素中所有的 rId 引用，并通过 RelationshipTransfer 转移资源
     */
    private void transferRelationships(XmlObject copiedElement) {
        Set<String> rIds = XmlUtils.findRelationshipIds(copiedElement);

        for (String sourceRelId : rIds) {
            String targetRelId = relTransfer.transfer(sourceRelId);
            if (!targetRelId.equals(sourceRelId)) {
                XmlUtils.replaceRelationshipId(copiedElement, sourceRelId, targetRelId);
            }
        }
    }

    /**
     * 重新分配书签 ID，避免与目标文档中的书签冲突
     */
    private void reassignBookmarkIds(XmlObject element) {
        // 短路：绝大多数段落不含书签。对 CTP（最常见）直接通过 POI API 判断，
        // 完全避免整段 xmlText() 序列化 + 正则遍历；其它类型用轻量 contains 兜底。
        if (element instanceof CTP) {
            if (((CTP) element).getBookmarkStartList().isEmpty()) {
                return;
            }
        } else if (!element.xmlText().contains("w:bookmarkStart")) {
            return;
        }
        String xml = element.xmlText();
        // 查找所有 bookmarkStart 的 id 属性
        java.util.regex.Pattern bmPattern = java.util.regex.Pattern.compile(
            "w:bookmarkStart[^>]*w:id=\"(\\d+)\"");
        java.util.regex.Matcher matcher = bmPattern.matcher(xml);

        Map<String, String> bookmarkIdMap = new HashMap<>();
        while (matcher.find()) {
            String oldId = matcher.group(1);
            if (!bookmarkIdMap.containsKey(oldId)) {
                int newId = idGenerator.nextBookmarkId();
                bookmarkIdMap.put(oldId, String.valueOf(newId));
            }
        }

        // 替换 bookmarkStart 和 bookmarkEnd 中的 ID
        for (Map.Entry<String, String> entry : bookmarkIdMap.entrySet()) {
            String oldId = entry.getKey();
            String newId = entry.getValue();
            // 替换 bookmarkStart 的 id
            XmlUtils.replaceRelationshipId(element, oldId, newId);
        }
    }
}
