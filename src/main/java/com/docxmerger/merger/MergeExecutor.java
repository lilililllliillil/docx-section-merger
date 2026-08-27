package com.docxmerger.merger;

import com.docxmerger.copier.ElementCopier;
import com.docxmerger.copier.HeaderFooterTransfer;
import com.docxmerger.extractor.StreamingSourceExtractor;
import com.docxmerger.lint.DocxLinter;
import com.docxmerger.lint.LintFinding;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.normalizer.SourceHeadingNormalizer;
import com.docxmerger.parser.HeadingDetector;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.renumberer.HeadingRenumberer;
import com.docxmerger.util.HeadingNumberingFixer;
import com.docxmerger.util.IdGenerator;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFSDT;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTBody;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.util.*;

/**
 * 合并执行器 - 顶层编排，按规则顺序执行合并操作
 */
public class MergeExecutor {
    private static final Logger LOG = LoggerFactory.getLogger(MergeExecutor.class);

    /**
     * 合并进度回调：done/total 为已完成/总步数（每条规则 1 步 + 末尾重编号 1 步），message 为阶段说明。
     */
    public interface ProgressCallback {
        void onProgress(int done, int total, String message);
    }

    /**
     * 执行合并计划（无进度回调，兼容旧调用方/CLI 与单元测试）
     */
    public static void execute(MergePlan plan) throws Exception {
        execute(plan, (done, total, msg) -> {});
    }

    /**
     * 执行合并计划，并在关键阶段上报进度（供 GUI 进度条使用）
     */
    public static void execute(MergePlan plan, ProgressCallback cb) throws Exception {
        execute(plan, cb, null);
    }

    /**
     * 执行合并计划，并在关键阶段上报进度；cancel 非空时支持用户中途取消（规则粒度）。
     * 命中取消即提前返回，且不写输出文件（避免半成品产物）。
     */
    public static void execute(MergePlan plan, ProgressCallback cb,
                               java.util.concurrent.atomic.AtomicBoolean cancel) throws Exception {
        LOG.info("开始执行合并计划...\n{}", plan);
        long t0 = System.currentTimeMillis();

        // 打开目标文档
        XWPFDocument targetDoc;
        // 兜底重新加载后的文档（合并末尾 write→reopen 以同步 POI 段落缓存）。
        // targetDoc 必须保持“事实上的 final”以便被 lambda（HeaderFooterTransfer）捕获，
        // 因此重新加载结果放在独立的 reloadedDoc 变量中，绝不重赋值 targetDoc。
        XWPFDocument reloadedDoc = null;
        try (FileInputStream fis = new FileInputStream(plan.getTargetFile().toFile())) {
            targetDoc = new XWPFDocument(fis);
        }
        if (cancel != null && cancel.get()) {
            LOG.info("合并已被用户取消（打开目标文档后）");
            return;
        }
        LOG.info("[性能] ①打开目标文档 耗时 {} ms", System.currentTimeMillis() - t0);

        // 初始化 ID 生成器
        IdGenerator idGenerator = new IdGenerator();
        idGenerator.initFromDocument(targetDoc);

        // 大文件优化：源文档<b>不再整篇打开为 XWPF DOM</b>。
        //  - sourcePkgs：源文档的 OPC 包（仅用于页眉/页脚部件级复制，绝不构建 DOM）。
        //  - fragmentCache：按 源文件 -> {章节号 -> 极简片段 XWPFDocument} 缓存流式抽取结果
        //    （片段仅含目标章节子树，DOM 体量从整篇 243MB 降到片段级，峰值堆 ~1.9GB -> ~350MB）。
        //  - fullSourceFallback：流式抽取失败时的按源文件整篇打开兜底（仍构建 DOM，但仅兜底路径）。
        Map<Path, OPCPackage> sourcePkgs = new HashMap<>();
        Map<Path, Map<String, XWPFDocument>> fragmentCache = new HashMap<>();
        Map<Path, XWPFDocument> fullSourceFallback = new HashMap<>();
        // 兜底整篇打开时的源章节树缓存（仅兜底路径使用，流式片段路径不建整篇树）
        Map<Path, SectionNode> fullSourceTrees = new HashMap<>();
        // 缓存源文档的页眉/页脚转移器（按源文档幂等转移一次）
        Map<Path, HeaderFooterTransfer> headerFooterTransfers = new HashMap<>();
        // 已对源文件执行过 opt-in 预处理（规范化/lint）的集合：按源文件只在首次遇到时执行一次。
        Set<Path> preparedSourceFiles = new HashSet<>();
        // 合并前预检（lint）的流式结果缓存：按源文件只计算一次；其 mislabeledBodyIndices
        // 用于片段抽取时就地降级 outlineLvl=9（不再要求整篇打开源 DOM）。
        Map<Path, StreamingSourceExtractor.LintResult> lintResultsBySource = new HashMap<>();
        // 预聚合：每个源文件涉及的全部目标章节号（流式批量抽取只需对源文件扫描两次）。
        Map<Path, Set<String>> sectionsBySource = new HashMap<>();
        for (MergeRule r : plan.getRules()) {
            sectionsBySource.computeIfAbsent(r.getSourceFile(), k -> new LinkedHashSet<>())
                    .add(r.getSourceSection());
        }

        // 缓存目标文档的章节树（跨规则复用）：目标文档（如 4.docx，几 MB）的章节树原本
        // 在每条规则里都整棵重建一次（SectionTreeBuilder.build 遍历全文），12 条规则累计
        // 约 7~8s。但插入块总是追加在锚点子树之后/之前，原始节点从不移动，且 findInsertionPoint
        // 通过锚点段落稳定的 CT 对象在实时 CTBody 定位（不依赖树位置），故缓存树对“以原始
        // 章节为锚点”的后续规则完全正确。仅当 findyByNumber 找不到目标（目标是上一条规则
        // 插入生成的章节）时才整棵重建并刷新缓存——零回归风险。
        SectionNode cachedTargetTree = null;
        // 跨规则累积"本次合并新插入的标题段落 CTP"（按源顺序）。
        // 末端重编号改为"局部重编号"：仅对这些插入进来的子树重新编号（按新父级 reroot），
        // 原目标文档已有的章节编号一律保留（"保原号"），从而修复全局重编号把 2.docx 原编号
        // 整个从根覆盖的问题。CHILD 模式：插入子树成为末位子章节并 reroot；SIBLING 模式：
        // 插入子树 reroot 后，其后续的原兄弟章节顺次后移（等价于原全局重编号的位移效果）。
        List<CTP> allInsertedHeadings = new ArrayList<>();

        int total = plan.getRules().size() + 1; // 每条规则 1 步 + 末尾重编号 1 步
        int done = 0;
        cb.onProgress(done, total, "准备合并…");

        // 是否强制整篇打开源文档：合并前预检(lintBeforeMerge)与整篇规范化(normalizeSources)
        // 均已流式化——都不再要求整篇打开源 DOM（峰值堆从整篇 ~3.7GB 降到片段级 ~350MB，
        // 见 StreamingSourceExtractor.lintSource / scanNormalize + 片段内 injectOutlineLvl9 /
        // 片段 DOM 上 DocxNormalizer.applyHeading）。forceFullDoc 恒为 false：默认走流式片段路径，
        // 仅当流式抽取失败（resolveFragment 返回 null）才回退到 resolveFullSource 的整篇打开兜底，
        // 兜底路径内仍会按 plan 执行整篇 normalize / lint（保持行为一致）。
        final boolean forceFullDoc = false;

        try {
            for (int i = 0; i < plan.getRules().size(); i++) {
                if (cancel != null && cancel.get()) {
                    LOG.info("合并已被用户取消，停止后续规则执行（已完成 {}/{}）",
                        done, plan.getRules().size());
                    cb.onProgress(done, total, "已取消");
                    return;
                }
                MergeRule rule = plan.getRules().get(i);
                Path srcFile = rule.getSourceFile();
                String section = rule.getSourceSection();
                LOG.info("=== 执行规则 {}/{}: {} ===", i + 1, plan.getRules().size(), rule);
                cb.onProgress(done, total,
                    "规则 " + (i + 1) + "/" + plan.getRules().size() + "：" + section
                        + " → " + rule.getTargetSection());

                long trStart = System.currentTimeMillis();

                // 解析源章节：默认优先"流式片段"（仅含目标章节子树，避免整篇 ~3.2GB DOM）；
                // 片段缺失或显式开启整篇预处理（normalize/lint）时回退到整篇打开。
                XWPFDocument sourceDoc;
                SectionNode sourceSection;
                try {
                    if (forceFullDoc) {
                        sourceDoc = resolveFullSource(srcFile, fullSourceFallback, preparedSourceFiles, plan);
                        SectionNode tree = fullSourceTrees.computeIfAbsent(srcFile,
                            f -> SectionTreeBuilder.build(sourceDoc));
                        sourceSection = tree.findByNumber(section);
                    } else {
                        // 合并前预检（lint）流式化：按源文件只计算一次，得到误标段落 body 序号，
                        // 片段抽取时就地降级 outlineLvl=9——不再要求整篇打开源 DOM（峰值 ~3.7GB -> ~350MB）。
                        Set<Integer> mislabeled = null;
                        if (plan.isLintBeforeMerge()) {
                            mislabeled = resolveLintMislabeled(srcFile, lintResultsBySource);
                        }
                        boolean normalize = plan.isNormalizeSources();
                        XWPFDocument frag = resolveFragment(srcFile, section, fragmentCache, sectionsBySource,
                            mislabeled, normalize);
                        if (frag != null) {
                            // 片段仅含目标章节子树：其章节树根的直接子节点即目标章节本身
                            // （无需在片段内复现整篇计数编号；编号由合并阶段 HeadingRenumberer 重写）。
                            sourceDoc = frag;
                            SectionNode tree = SectionTreeBuilder.build(frag);
                            sourceSection = tree.getChildren().isEmpty() ? null : tree.getChildren().get(0);
                        } else {
                            LOG.warn("[流式] 章节 {} 未在片段中命中，回退整篇打开源 {}", section, srcFile);
                            sourceDoc = resolveFullSource(srcFile, fullSourceFallback, preparedSourceFiles, plan);
                            SectionNode tree = fullSourceTrees.computeIfAbsent(srcFile,
                                f -> SectionTreeBuilder.build(sourceDoc));
                            sourceSection = tree.findByNumber(section);
                        }
                    }
                } catch (Exception openEx) {
                    LOG.error("打开/解析源文件失败，跳过规则 {}：{}", rule, openEx.getMessage());
                    done++;
                    cb.onProgress(done, total,
                        "规则 " + (i + 1) + "/" + plan.getRules().size() + " 失败（源打开错误）");
                    continue;
                }

                // 转移源文档的页眉/页脚部件（幂等，按源文档仅一次；基于整篇源 pkg，绝不构建 DOM）
                OPCPackage srcPkg = sourcePkgs.computeIfAbsent(srcFile, f -> {
                    try {
                        return OPCPackage.open(f.toFile());
                    } catch (Exception e) {
                        throw new RuntimeException("无法打开源文件 OPC 包: " + f, e);
                    }
                });
                headerFooterTransfers
                    .computeIfAbsent(srcFile, p -> new HeaderFooterTransfer(srcPkg, targetDoc, idGenerator))
                    .transfer();

                if (sourceSection == null) {
                    LOG.warn("源文档中找不到章节 {}，跳过该规则", section);
                    done++;
                    cb.onProgress(done, total,
                        "已完成规则 " + (i + 1) + "/" + plan.getRules().size() + "（章节未找到）");
                    continue;
                }

                if (plan.isDryRun()) {
                    dryRunRule(sourceDoc, targetDoc, rule, sourceSection);
                    done++;
                    cb.onProgress(done, total,
                        "已完成规则 " + (i + 1) + "/" + plan.getRules().size() + "（试运行）");
                    continue;
                }

                // 执行合并（目标树缓存：首次构建，后续同源规则复用，仅当找不到目标章节时才重建）
                cachedTargetTree = executeRule(sourceDoc, targetDoc, rule, idGenerator,
                    sourceSection, cachedTargetTree, allInsertedHeadings);
                LOG.info("[性能] 规则{}/{} 总耗时 {} ms（含首次源打开/预处理）",
                    i + 1, plan.getRules().size(), System.currentTimeMillis() - trStart);

                done++;
                cb.onProgress(done, total,
                    "已完成规则 " + (i + 1) + "/" + plan.getRules().size());

                // 注意：此处不再对目标文档做全量序列化/反序列化(reloadDocument)。
                // SectionTreeBuilder 与 findInsertionPoint 已改为直接读取 CTBody 底层 XML，
                // 该 XML 在 moveXml 之后始终最新，因此无需 reload 即可反映已插入的元素，
                // 既能保证多规则顺序正确，又避免了 200MB 级大文档反复全量读写导致的 OOM。
            }

            // 源资源已不再需要：尽早释放以降低后续重编号/reload/保存阶段的峰值内存，避免大文档 OOM。
            //  - 兜底整篇 DOM（243MB 级）在此释放（最高优先）；
            //  - 流式片段（极小）与整篇 OPC 包（仅 ZIP 结构）一并释放。
            for (XWPFDocument doc : fullSourceFallback.values()) {
                try { doc.close(); } catch (Exception ignore) {}
            }
            fullSourceFallback.clear();
            fullSourceTrees.clear();
            for (Map<String, XWPFDocument> m : fragmentCache.values()) {
                for (XWPFDocument d : m.values()) {
                    try { d.close(); } catch (Exception ignore) {}
                }
            }
            fragmentCache.clear();
            for (OPCPackage pkg : sourcePkgs.values()) {
                try { pkg.close(); } catch (Exception ignore) {}
            }
            sourcePkgs.clear();
            headerFooterTransfers.clear();
            lintResultsBySource.clear();

            if (cancel != null && cancel.get()) {
                LOG.info("合并已被用户取消，跳过重编号与保存（已完成 {}/{} 条规则）",
                    done, plan.getRules().size());
                cb.onProgress(done, total, "已取消");
                return;
            }

            if (!plan.isDryRun()) {
                // 最终重编号标题：改为"局部重编号"——仅对合并新插入进来的子树按新父级 reroot，
                // 目标文档原有章节编号一律保留（"保原号"），修复全局重编号把 2.docx 原编号
                // 整个从根覆盖的问题。CHILD：插入子树成为末位子章节；SIBLING：插入子树 reroot
                // 后后续原兄弟顺次后移（位移效果同原全局重编号）。
                // SectionTreeBuilder 已基于 CTBody 实时读取，无需 reload。
                LOG.info("=== 执行标题局部重编号（保原号）===");
                cb.onProgress(done, total, "重编号标题…");
                long tp0 = System.currentTimeMillis();
                HeadingRenumberer.renumberLocal(targetDoc, allInsertedHeadings);
                long tp1 = System.currentTimeMillis();

                // 后处理：清除所有标题段落中残留的 run 级直接格式化（rPr）。
                // HeadingRenumberer.replaceHeadingNumber() 调用 run.setText() 时 POI 可能重建 rPr，
                // 导致在 ElementCopier 中提前清除的 rPr 复活。此处是保存前的最后机会，
                // 确保目标文档的 HeadingN 段落样式完全控制标题外观。
                stripHeadingRunFormatting(targetDoc);

                // 最后再次修复双重编号：HeadingRenumberer 内部虽已调用一次，
                // 但 ElementCopier 后续可能为标题段落设置/重映射列表编号，
                // 因此在 strip rPr 之后再做一次兜底，确保文本编号段落不再叠加样式自动编号。
                HeadingNumberingFixer.fix(targetDoc);
                long tp2 = System.currentTimeMillis();

                done++;
                cb.onProgress(done, total, "保存输出文件…");

                if (cancel != null && cancel.get()) {
                    LOG.info("合并已被用户取消，跳过重新加载与保存");
                    cb.onProgress(done, total, "已取消");
                    return;
                }

                // 关键兜底：合并时 ElementCopier 用底层 CT 操作插入段落，导致 POI 内部
                // XWPFParagraph 缓存与 CTBody 实际序列化的 CTP 不一致——基于 XWPFParagraph
                // （或章节树节点）写入的 pPr/numId 改动不会被 write() 序列化，从而 fix 的
                // numId=0 在文件中丢失、双重编号回归。
                // 解决：先把当前内存文档完整写出到字节流、再重新打开为新 XWPFDocument
                // （结果存入独立的 reloadedDoc，不改写 targetDoc 以保持 lambda 捕获的
                // effectively-final），此时 POI 段落对象与底层 CTP 完全同步，再调用
                // HeadingNumberingFixer.fix 即可被真实序列化到输出文件。开销仅一次
                // write+read（合并末尾一次性）。
                XWPFDocument finalDoc = targetDoc;
                java.nio.file.Path tmpReload = null;
                try {
                    // 兜底重新加载：把目标文档流式写出到“临时文件”（而非整篇字节数组），
                    // 再从临时文件重新打开为新 XWPFDocument。这样既同步 POI 段落缓存
                    // （让 numId=0 兜底真正序列化），又避免“字节数组 + 重开文档”双份整篇驻留内存，
                    // 对大目标文档可显著降低峰值内存、规避 OOM。临时文件用完即删。
                    // 注意：targetDoc.close() 必须仅在“重开成功”后执行——若重开失败，
                    // 仍要以内存中的 targetDoc 直接写出（此时它尚未被关闭），否则会落到
                    // “已关闭文档再 write”的 IOException（no core document found 兜底分支）。
                    tmpReload = java.nio.file.Files.createTempFile("merge-reload-", ".docx");
                    try (FileOutputStream tfos = new FileOutputStream(tmpReload.toFile())) {
                        targetDoc.write(tfos);
                    }
                    reloadedDoc = new XWPFDocument(new FileInputStream(tmpReload.toFile()));
                    LOG.info("[兜底] 已重新加载目标文档以同步段落缓存，准备最终 fix");
                    finalDoc = reloadedDoc;
                    // 仅当重开成功，才关闭旧内存文档，避免两份大文档同时驻留内存导致 OOM
                    try { targetDoc.close(); } catch (Exception ignore) {}
                } catch (Exception reloadEx) {
                    LOG.warn("[兜底] 重新加载目标文档失败，退而直接 fix+保存内存文档: {}",
                        reloadEx.getMessage());
                    // targetDoc 此时尚未关闭，可直接写出（等价于旧路径的“不重开”分支）
                    finalDoc = targetDoc;
                }
                HeadingNumberingFixer.fix(finalDoc);

                if (cancel != null && cancel.get()) {
                    LOG.info("合并已被用户取消，跳过保存输出文件");
                    cb.onProgress(done, total, "已取消");
                    if (tmpReload != null) {
                        try { java.nio.file.Files.deleteIfExists(tmpReload); } catch (Exception ignore) {}
                    }
                    return;
                }

                // 保存输出文件（直接流式写出，不在内存中缓存整篇文档）
                LOG.info("保存输出文件: {}", plan.getOutputFile());
                try (FileOutputStream fos = new FileOutputStream(plan.getOutputFile().toFile())) {
                    finalDoc.write(fos);
                }
                long tp3 = System.currentTimeMillis();
                LOG.info("[性能] ②重编号 {} ms, ③strip {} ms, ④保存 {} ms",
                    tp1 - tp0, tp2 - tp1, tp3 - tp2);
                if (tmpReload != null) {
                    try { java.nio.file.Files.deleteIfExists(tmpReload); } catch (Exception ignore) {}
                }
                LOG.info("合并完成！");
                cb.onProgress(done, total, "合并完成");
            }

        } finally {
            // 关闭所有文档（源侧资源已在主流程尽早释放，此处兜底关闭目标文档）
            try { targetDoc.close(); } catch (Exception ignore) {}
            if (reloadedDoc != null) {
                try { reloadedDoc.close(); } catch (Exception ignore) {}
            }
        }
    }

    /**
     * 执行单条合并规则。
     *
     * @param cachedTargetTree 上一条规则缓存的目标树（可能为 null）；本方法优先复用，
     *                        仅当其中找不到本规则的目标章节时才整棵重建，并返回更新后的树。
     * @return 本条规则执行后的目标树（供调用方缓存到下一次规则）
     */
    private static SectionNode executeRule(XWPFDocument sourceDoc, XWPFDocument targetDoc,
                                           MergeRule rule, IdGenerator idGenerator,
                                           SectionNode sourceSection,
                                           SectionNode cachedTargetTree,
                                           List<CTP> allInsertedHeadings) {
        // 1. 源章节已由调用方解析并传入（流式片段取树根 / 整篇兜底取 findByNumber）。
        long er0 = System.currentTimeMillis();
        long er1 = er0; // 源树已在调用方构建，此处不再建整篇树
        if (sourceSection == null) {
            LOG.warn("源文档中找不到章节 {}，跳过该规则（区间展开可能包含不存在的编号）",
                rule.getSourceSection());
            // 源章节缺失不影响目标树缓存，返回原缓存（null 时调用方下次会重建）
            return cachedTargetTree != null ? cachedTargetTree : SectionTreeBuilder.build(targetDoc);
        }
        // 源章节在源文档中的真实检测层级（与逐段 detectHeadingLevel 同尺度），
        // 用于让 ElementCopier 识别“层级错乱的正文小标题”（比源章节还浅的伪标题）并降级。
        int sourceChapterLevel = 0;
        XWPFParagraph srcChapterHeading = sourceSection.getHeadingParagraph();
        if (srcChapterHeading != null) {
            java.util.Optional<Integer> chLvl = HeadingDetector.detectHeadingLevel(srcChapterHeading);
            if (chLvl.isPresent()) {
                sourceChapterLevel = chLvl.get();
            }
        }
        // 章节级源预处理（大文件优化）：仅对“本规则定位到的源章节”做标题样式规范化与层级校正，
        // 复用上方已为定位章节构建一次的源树计算层级，绝不再对整篇 243MB 源文档扫描/建树。
        // 等价性：被合并的正是该章节内的段落，其 rPr 清理与 HeadingN/outlineLvl 校正结果，
        // 与旧实现“整篇预处理”对该章节的处理完全一致；其余未合并章节不进产物，无影响。
        try {
            List<XWPFParagraph> sectionParas = collectSectionParagraphs(sourceSection);
            SourceHeadingNormalizer.normalize(sectionParas);
            SourceHeadingNormalizer.normalizeHeadingLevels(buildSectionLevelMap(sourceSection));
        } catch (Exception e) {
            LOG.warn("源章节级预处理失败（按原样合并）: {}", e.getMessage());
        }

        List<IBodyElement> sourceElements = sourceSection.getAllElements();
        LOG.info("从源文档提取章节 {}，共 {} 个元素", rule.getSourceSection(), sourceElements.size());

        // 2. 解析目标文档章节树（优先复用缓存，避免每条规则整棵重建 4.docx）。
        //    缓存树对“以原始章节为锚点”的后续规则完全正确：插入块总是追加在锚点子树之后/之前，
        //    原始节点从不移动，且 findInsertionPoint 通过锚点段落稳定的 CT 对象在实时 CTBody
        //    定位（不依赖树位置）。仅当 findyByNumber 找不到目标章节（目标是上一条规则插入
        //    生成的）时才整棵重建并刷新缓存——零回归风险。
        long er2 = System.currentTimeMillis();
        SectionNode targetTree = cachedTargetTree;
        if (targetTree == null) {
            targetTree = SectionTreeBuilder.build(targetDoc);
        } else if (targetTree.findByNumber(rule.getTargetSection()) == null) {
            LOG.info("[性能] 目标章节 {} 不在缓存树中（应为上条规则插入生成），整棵重建目标树",
                rule.getTargetSection());
            targetTree = SectionTreeBuilder.build(targetDoc);
        }
        long er3 = System.currentTimeMillis();
        SectionNode targetSection = targetTree.findByNumber(rule.getTargetSection());

        int insertIndex;
        int levelDelta = 0;
            if (targetSection != null) {
                // 根据插入模式确定插入位置
                boolean childMode = rule.getInsertMode() == MergeRule.InsertMode.CHILD;
                insertIndex = findInsertionPoint(targetDoc, targetSection, childMode);
                LOG.info("目标章节 {} 找到，插入位置: {} (模式: {})", rule.getTargetSection(), insertIndex,
                    childMode ? "CHILD" : "SIBLING");

            // 根据插入模式计算标题级别偏移量
            int targetLevel = targetSection.getHeadingLevel();
            int sourceLevel = sourceSection.getHeadingLevel();

            if (rule.getInsertMode() == MergeRule.InsertMode.CHILD) {
                // 变子目录：源章节应作为目标章节的子章节，级别 = 目标级别 + 1
                levelDelta = (targetLevel + 1) - sourceLevel;
                LOG.info("插入模式=变子目录, 源级别={}, 目标级别={}, 偏移={}",
                    sourceLevel, targetLevel, levelDelta);
            } else {
                // 同级目录：源章节应与目标章节同级
                levelDelta = targetLevel - sourceLevel;
                LOG.info("插入模式=同级目录, 源级别={}, 目标级别={}, 偏移={}",
                    sourceLevel, targetLevel, levelDelta);
            }

            // 顶层短标签标题（如 "2、输入要素描述" / "输入画面设计" / "功能描述"）：
            // 在源文档里被错误地标成一级标题，合并后即便作为同级插入也会以最大的 Heading 出现，
            // 反而比真实深层章节更醒目。这里额外下沉一级（levelDelta +1），使其作为目标章节的
            // 下一级子标题，视觉上与上下文/真实章节一致，且不破坏章节树
            //（仍为标题，子内容可正常提取；绝不像“降级为正文”那样塌缩大纲）。
            XWPFParagraph srcHeading = sourceSection.getHeadingParagraph();
            if (srcHeading != null && SourceHeadingNormalizer.isTopLevelShortLabel(srcHeading)) {
                levelDelta += 1;
                LOG.info("源章节为顶层短标签标题({}), 额外下沉一级 -> levelDelta={}",
                        srcHeading.getText() != null ? srcHeading.getText().trim() : "", levelDelta);
            }
        } else {
            // 目标章节不存在：在文档末尾插入，或尝试找到最近的位置
            insertIndex = findClosestInsertionPoint(targetDoc, targetTree, rule.getTargetSection());
            LOG.warn("目标章节 {} 未找到，在位置 {} 插入", rule.getTargetSection(), insertIndex);
        }

        // 3. 拷贝元素（应用标题级别调整）
        ElementCopier copier = new ElementCopier(sourceDoc, targetDoc, idGenerator, levelDelta, sourceChapterLevel);
        int copiedCount = copier.copy(sourceElements, insertIndex);
        // 累积本次规则新插入的标题段落 CTP（供末端局部重编号使用，保留目标原编号）。
        allInsertedHeadings.addAll(copier.getInsertedHeadingCTPs());
        long er4 = System.currentTimeMillis();
        LOG.info("成功拷贝 {} 个元素到位置 {}", copiedCount, insertIndex);
        LOG.info("[性能] 规则内部: 源树构建 {} ms(仅首次非0), 目标树构建 {} ms, 拷贝 {} ms",
            er1 - er0, er3 - er2, er4 - er3);
        return targetTree;
    }

    /**
     * 试运行：打印规则执行计划
     */
    private static void dryRunRule(XWPFDocument sourceDoc, XWPFDocument targetDoc,
                                    MergeRule rule, SectionNode sourceSection) {
        System.out.println("\n[试运行] 规则: " + rule);

        // 打印源章节结构（源章节已由调用方解析并传入）
        if (sourceSection != null) {
            System.out.println("  源章节 " + rule.getSourceSection() + ": " + sourceSection.getHeadingText());
            System.out.println("  包含元素数: " + sourceSection.getAllElements().size());
            System.out.println("  子章节数: " + sourceSection.getChildren().size());
        } else {
            System.out.println("  [警告] 源文档中找不到章节: " + rule.getSourceSection());
        }

        // 打印目标章节信息
        SectionNode targetTree = SectionTreeBuilder.build(targetDoc);
        SectionNode targetSection = targetTree.findByNumber(rule.getTargetSection());
        if (targetSection != null) {
            System.out.println("  目标章节 " + rule.getTargetSection() + ": " + targetSection.getHeadingText());
        } else {
            System.out.println("  [警告] 目标文档中找不到章节: " + rule.getTargetSection());
            System.out.println("  将在最近位置插入");
        }
    }

    /**
     * 解析源文件的流式片段（批抽取并缓存）。片段仅含目标章节子树，体量远小于整篇源文档，
     * 从而避免为合并十几个小章节而把整篇 243MB 源文档解析成 XWPF DOM（峰值堆 ~3.2GB）。
     *
     * <p>若流式批量抽取整文件失败，将空映射写入缓存以避免对同文件后续规则重复重试，
     * 并抛出 {@link StreamingSourceExtractor.StreamingExtractException} 供调用方回退整篇打开。</p>
     *
     * @return 该章节对应的极简 XWPFDocument；未命中（流式未定位到）返回 null（调用方回退整篇）
     */
    private static XWPFDocument resolveFragment(Path srcFile, String section,
            Map<Path, Map<String, XWPFDocument>> fragmentCache,
            Map<Path, Set<String>> sectionsBySource, Set<Integer> mislabeledBodyIndices,
            boolean normalize)
            throws StreamingSourceExtractor.StreamingExtractException {
        Map<String, XWPFDocument> m = fragmentCache.get(srcFile);
        if (m == null) {
            try {
                m = StreamingSourceExtractor.extractSections(srcFile, sectionsBySource.get(srcFile),
                    mislabeledBodyIndices, normalize);
            } catch (StreamingSourceExtractor.StreamingExtractException e) {
                fragmentCache.put(srcFile, Collections.emptyMap()); // 标记：不再重试，后续直接回退
                throw e;
            }
            fragmentCache.put(srcFile, m);
        }
        return m.get(section);
    }

    /**
     * 按源文件懒计算流式预检结果（lint），缓存复用；失败时返回空集合（跳过预检，不阻断合并）。
     * 仅在首次遇到某源文件时真正扫描一次，后续同源规则复用。
     */
    private static Set<Integer> resolveLintMislabeled(Path srcFile,
            Map<Path, StreamingSourceExtractor.LintResult> lintResultsBySource) {
        StreamingSourceExtractor.LintResult r = lintResultsBySource.get(srcFile);
        if (r == null) {
            try {
                r = StreamingSourceExtractor.lintSource(srcFile);
            } catch (Exception e) {
                LOG.warn("[流式Lint] 源文档 {} 预检失败，跳过预检（按原样合并）: {}",
                    srcFile, e.getMessage());
                r = new StreamingSourceExtractor.LintResult(Collections.emptySet(),
                    Collections.emptyList(), 0);
            }
            lintResultsBySource.put(srcFile, r);
            LOG.warn("[流式Lint] 源文档 {} 预检发现 {} 处误标正文标题（将自动降级 outlineLvl=9 以避免合并膨胀）",
                srcFile, r.mislabeledBodyIndices.size());
            // 仅示例前 10 条，避免大文档海量日志淹没关键信息
            int shown = 0;
            for (String s : r.mislabeledSamples) {
                if (shown++ >= 10) break;
                LOG.warn("    {}", s);
            }
            if (r.mislabeledSamples.size() > 10) {
                LOG.warn("    …（其余 {} 条略）", r.mislabeledSamples.size() - 10);
            }
        }
        return r.mislabeledBodyIndices;
    }

    /**
     * 回退：整篇打开源文档（构建 DOM）并缓存。仅当显式开启整篇预处理
     * （normalizeSources / lintBeforeMerge）或流式片段缺失时调用，按源文件只打开一次。
     * 内部的 opt-in 整篇预处理（规范化 / lint 预检）同样按源文件只执行一次。
     */
    private static XWPFDocument resolveFullSource(Path srcFile,
            Map<Path, XWPFDocument> fullSourceFallback, Set<Path> preparedSourceFiles,
            MergePlan plan) throws Exception {
        XWPFDocument doc = fullSourceFallback.get(srcFile);
        if (doc == null) {
            try (FileInputStream fis = new FileInputStream(srcFile.toFile())) {
                doc = new XWPFDocument(fis);
            }
            // opt-in 整篇预处理（规范化 / lint 预检）按源文件只执行一次
            if (preparedSourceFiles.add(srcFile)) {
                if (plan.isNormalizeSources()) {
                    try {
                        DocxNormalizer.normalize(doc);
                    } catch (Exception e) {
                        LOG.warn("规范化源文档失败（按原样合并）: {}", e.getMessage());
                    }
                }
                if (plan.isLintBeforeMerge()) {
                    try {
                        List<LintFinding> findings = DocxLinter.lint(doc);
                        if (!findings.isEmpty()) {
                            long mis = findings.stream()
                                .filter(f -> f.type == LintFinding.Type.MISLABELED_BODY_HEADING)
                                .count();
                            LOG.warn("[DocxLinter] 源文档 {} 预检发现 {} 处可能的不规范标题"
                                    + "（其中 {} 处误标正文标题），将自动降级以避免合并膨胀",
                                srcFile, findings.size(), mis);
                            // 仅示例前 10 条，避免大文档海量日志淹没关键信息
                            int shown = 0;
                            for (LintFinding f : findings) {
                                if (shown++ >= 10) break;
                                LOG.warn("    {}", f);
                            }
                            if (findings.size() > 10) {
                                LOG.warn("    …（其余 {} 条略）", findings.size() - 10);
                            }
                            // 复用本次 lint 结果做规范化，避免对超大文档二次全量扫描
                            int fixed = DocxLinter.normalize(doc, findings);
                            if (fixed > 0) {
                                LOG.info("[DocxLinter] 已自动规范化 {} 处误标正文标题", fixed);
                            }
                        }
                    } catch (Exception e) {
                        LOG.warn("源文档预检失败（按原样合并）: {}", e.getMessage());
                    }
                }
            }
            fullSourceFallback.put(srcFile, doc);
        }
        return doc;
    }

    /**
     * 在目标文档中找到目标章节的插入点
     *
     * CHILD模式：在目标章节标题/直接内容之后、子章节之前插入
     *   使新插入的章节成为目标章节的第一个子章节
     * SIBLING模式：在目标章节所有内容（包括子章节）之后插入
     *   使新插入的章节成为目标章节的同级（兄弟）
     */
    /**
     * 在目标文档中找到目标章节的插入点（基于 CTBody 底层 XML，moveXml 之后始终最新）。
     *
     * 与 ElementCopier.moveAll 的批量插入逻辑保持一致：插入位置以 body 中 w:p / w:tbl 的
     * 顺序序号计（sectPr 等非内容元素不计入），避免原 getBodyElements() 索引空间与
     * 底层 p/tbl 序号空间不一致的问题。
     *
     * @return 应插入到的 p/tbl 序号（在序号处元素之前插入；返回总数表示追加到末尾）
     */
    private static int findInsertionPoint(XWPFDocument targetDoc, SectionNode targetSection, boolean childMode) {
        CTBody body = targetDoc.getDocument().getBody();
        IBodyElement anchor = resolveAnchor(targetSection, childMode);
        if (anchor == null) {
            return countBodyPTbl(body);
        }
        return indexAfter(body, anchor);
    }

    /**
     * 解析目标章节的"锚点元素"：即插入点应落在其之后的那个 body 元素。
     *
     * <p>CHILD 与 SIBLING 都插在目标<b>整棵子树</b>之后（取 getAllElements 最后一项）：
     *  - SIBLING：levelDelta = targetLevel - sourceLevel，成为目标章节的同级（兄弟），插在子树末。
     *  - CHILD ：levelDelta = (targetLevel + 1) - sourceLevel，成为目标章节的<b>最后一个子章节</b>
     *    （末位追加），插在子树末。两种模式仅靠层级偏移区分，物理落点一致。
     *    旧实现 CHILD 取 getDirectBodyElements 末项（插在首个子章节之前，成为第一个子章节），
     *    与"保原号+末位追加"策略不符；现统一为末位追加。</p>
     */
    private static IBodyElement resolveAnchor(SectionNode section, boolean childMode) {
        List<IBodyElement> all = section.getAllElements();
        if (!all.isEmpty()) {
            return all.get(all.size() - 1);
        }
        return section.getHeadingParagraph();
    }

    /**
     * 返回锚点元素之后的插入序号：遍历 CTBody 的 w:p / w:tbl 子节点，按实例身份匹配锚点的 CT 对象。
     */
    private static int indexAfter(CTBody body, IBodyElement anchor) {
        XmlObject anchorCT = getCT(anchor);
        XmlCursor cursor = body.newCursor();
        int idx = 0;
        try {
            if (cursor.toFirstChild()) {
                do {
                    QName q = cursor.getName();
                    if (q != null) {
                        String local = q.getLocalPart();
                        if ("p".equals(local) || "tbl".equals(local)) {
                            if (anchorCT != null && cursor.getObject() == anchorCT) {
                                return idx + 1;
                            }
                            idx++;
                        }
                    }
                } while (cursor.toNextSibling());
            }
        } finally {
            cursor.dispose();
        }
        // 未匹配到锚点（理论上不应发生）：追加到末尾
        return idx;
    }

    /** CTBody 中 w:p / w:tbl 直接子节点的数量（即批量插入使用的序号空间大小） */
    private static int countBodyPTbl(CTBody body) {
        int count = 0;
        XmlCursor cursor = body.newCursor();
        try {
            if (cursor.toFirstChild()) {
                do {
                    QName q = cursor.getName();
                    if (q != null) {
                        String local = q.getLocalPart();
                        if ("p".equals(local) || "tbl".equals(local)) {
                            count++;
                        }
                    }
                } while (cursor.toNextSibling());
            }
        } finally {
            cursor.dispose();
        }
        return count;
    }

    /** 获取 body 元素底层 CT 对象（用于在 CTBody 中按实例身份定位） */
    private static XmlObject getCT(IBodyElement element) {
        try {
            if (element instanceof XWPFParagraph) {
                return ((XWPFParagraph) element).getCTP();
            }
            if (element instanceof XWPFTable) {
                return ((XWPFTable) element).getCTTbl();
            }
            // SDT 等：通过反射取底层 CT 对象（方法名可能为 getCTSdt / getCTObject）
            for (java.lang.reflect.Method m : element.getClass().getMethods()) {
                if (m.getParameterCount() == 0
                        && XmlObject.class.isAssignableFrom(m.getReturnType())
                        && (m.getName().equals("getCTSdt") || m.getName().equals("getCTObject"))) {
                    return (XmlObject) m.invoke(element);
                }
            }
        } catch (Exception ignored) {
            // 取不到则返回 null，调用方退化为追加到末尾
        }
        return null;
    }

    /**
     * 递归收集某个源章节内的全部段落（含各级子章节标题、直接内容、以及表格单元格内段落），
     * 供章节级预处理使用。等价于旧实现“整篇 doc.getParagraphs()”对该章节所覆盖段落的集合，
     * 但不会触碰章节之外的数十万段落。
     */
    private static List<XWPFParagraph> collectSectionParagraphs(SectionNode section) {
        List<XWPFParagraph> out = new ArrayList<>();
        java.util.Deque<SectionNode> stack = new java.util.ArrayDeque<>();
        stack.push(section);
        while (!stack.isEmpty()) {
            SectionNode n = stack.pop();
            XWPFParagraph hp = n.getHeadingParagraph();
            if (hp != null) out.add(hp);
            for (SectionNode c : n.getChildren()) stack.push(c);
            for (IBodyElement e : n.getDirectBodyElements()) {
                if (e instanceof XWPFParagraph) {
                    out.add((XWPFParagraph) e);
                } else if (e instanceof XWPFTable) {
                    for (XWPFTableRow row : ((XWPFTable) e).getRows()) {
                        for (XWPFTableCell cell : row.getTableCells()) {
                            out.addAll(cell.getParagraphs());
                        }
                    }
                }
            }
        }
        return out;
    }

    /**
     * 用已构建的源树，为某章节内的每个标题段落生成“段落 → 树位置层级”映射，
     * 供章节级层级校正（normalizeHeadingLevels(Map)）使用，避免再建一次整篇树。
     */
    private static java.util.Map<XWPFParagraph, Integer> buildSectionLevelMap(SectionNode section) {
        java.util.Map<XWPFParagraph, Integer> map = new java.util.HashMap<>();
        java.util.Deque<SectionNode> stack = new java.util.ArrayDeque<>();
        stack.push(section);
        while (!stack.isEmpty()) {
            SectionNode n = stack.pop();
            XWPFParagraph hp = n.getHeadingParagraph();
            if (hp != null) map.put(hp, n.getHeadingLevel());
            for (SectionNode c : n.getChildren()) stack.push(c);
        }
        return map;
    }

    /**
     * 当目标章节不存在时，找到最近的插入位置
     * 尝试找到目标章节编号的父章节，在其末尾插入
     */
    private static int findClosestInsertionPoint(XWPFDocument targetDoc, SectionNode targetTree,
                                                  String targetSectionNumber) {
        CTBody body = targetDoc.getDocument().getBody();

        // 尝试找到父章节
        String parentNumber = com.docxmerger.util.SectionNumberUtils.parent(targetSectionNumber);
        if (!parentNumber.isEmpty()) {
            SectionNode parentNode = targetTree.findByNumber(parentNumber);
            if (parentNode != null) {
                // 在父章节的所有内容之后插入
                List<IBodyElement> parentElements = parentNode.getAllElements();
                IBodyElement anchor = parentElements.isEmpty()
                        ? parentNode.getHeadingParagraph()
                        : parentElements.get(parentElements.size() - 1);
                if (anchor != null) {
                    return indexAfter(body, anchor);
                }
                return countBodyPTbl(body);
            }
        }

        // 默认：在文档末尾插入
        return countBodyPTbl(body);
    }

    /**
     * 后处理：清除文档中所有标题段落内 run 的直接格式化（w:rPr）。
     * 确保标题外观完全由目标文档的 HeadingN 段落样式控制，
     * 避免源文档残留的字体/颜色/粗细等 run 级格式覆盖段落样式。
     *
     * 必须在 HeadingRenumberer.renumber() 之后调用（因为重编号的 setText 可能重建 rPr），
     * 且在文档保存之前调用（确保写出的 XML 是干净的）。
     */
    private static void stripHeadingRunFormatting(XWPFDocument doc) {
        int cleaned = 0;
        try {
            for (XWPFParagraph para : doc.getParagraphs()) {
                if (HeadingDetector.detectHeadingLevel(para).isPresent()) {
                    org.openxmlformats.schemas.wordprocessingml.x2006.main.CTP ctp = para.getCTP();
                    // 清除所有真实标题段落的 run 级直接格式化，使其外观完全由段落样式控制。
                    // 不再限定 pStyle 必须以 "heading" 开头——WPS/中文模板常用数字 styleId
                    // （如 3/4/5/6 对应 heading 1/2/3/4），按样式名过滤会漏掉这些标题。
                    for (var run : ctp.getRList()) {
                        if (run.isSetRPr()) {
                            run.unsetRPr();
                            cleaned++;
                        }
                    }
                }
            }
            if (cleaned > 0) {
                LOG.info("后处理：清除了 {} 个标题 run 的直接格式化（rPr）", cleaned);
            }
        } catch (Exception e) {
            LOG.warn("后处理清除标题 run 格式化时异常（非致命）: {}", e.getMessage());
        }
    }
}
