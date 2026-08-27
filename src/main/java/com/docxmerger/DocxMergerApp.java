package com.docxmerger;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.commons.cli.*;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.FileInputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

/**
 * DOCX 章节合并工具 - 命令行入口
 *
 * 用法示例:
 *   java -jar docx-section-merger.jar -t target.docx -o merged.docx --rules "source.docx:1.1->3.1,source2.docx:2->5"
 *   java -jar docx-section-merger.jar --list-sections file.docx
 */
public class DocxMergerApp {
    private static final Logger LOG = LoggerFactory.getLogger(DocxMergerApp.class);

    public static void main(String[] args) {
        // 大文档支持：放宽 POI 的 zip 条目数与单条目文本大小上限。
        // 默认 MAX_FILE_COUNT=1000 会把含大量嵌入部件（图片/媒体/页眉页脚）的大文档误判为"潜在恶意"而拒绝打开；
        // 真实大文档（如 200MB+ 的 docx）合法地拥有远超 1000 的条目数，这里提高到足以容纳的范围。
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024); // 单条目文本上限 512MB

        Options options = buildOptions();

        try {
            CommandLineParser parser = new DefaultParser();
            CommandLine cmd = parser.parse(options, args);

            // 模式1：列出文档章节结构
            if (cmd.hasOption("list-sections")) {
                listSections(cmd.getOptionValue("list-sections"));
                return;
            }

            // 模式1.5：独立规范化（处理层级藏在展平 TOC 的病理文档）
            if (cmd.hasOption("normalize")) {
                String in = cmd.getOptionValue("normalize");
                String out = cmd.getOptionValue("o");
                if (out == null) {
                    System.err.println("规范化模式需要 -o 指定输出文件");
                    System.exit(1);
                }
                DocxNormalizer.normalize(in, out);
                System.out.println("规范化完成 -> " + out);
                return;
            }

            // 模式2：执行合并
            if (!cmd.hasOption("t") || !cmd.hasOption("o") || !cmd.hasOption("rules")) {
                HelpFormatter formatter = new HelpFormatter();
                formatter.setWidth(120);
                formatter.printHelp("docx-section-merger", options, true);
                System.out.println();
                System.out.println("示例:");
                System.out.println("  列出章节: docx-section-merger --list-sections file.docx");
                System.out.println("  合并文档: docx-section-merger -t target.docx -o merged.docx --rules \"source.docx:1.1->3.1\"");
                System.out.println("  多条规则: docx-section-merger -t target.docx -o merged.docx --rules \"a.docx:1.1->3.1,b.docx:2->5\"");
                System.out.println("  同级插入: docx-section-merger -t target.docx -o merged.docx --rules \"source.docx:1.1->3.1:sibling\"");
                System.out.println("  区间插入: docx-section-merger -t target.docx -o merged.docx --rules \"source.docx:3.1-3.8->2.2:sibling\" (展开为3.1..3.8，自动逆序保持正序)");
                return;
            }

            MergePlan plan = buildPlan(cmd);

            // 试运行模式
            if (cmd.hasOption("dry-run")) {
                plan.setDryRun(true);
                System.out.println("[试运行模式]");
            }

            // 合并前规范化源文档
            if (cmd.hasOption("normalize-sources")) {
                plan.setNormalizeSources(true);
            }

            System.out.println(plan);
            MergeExecutor.execute(plan);

            if (plan.isDryRun()) {
                System.out.println("\n[试运行完成，未生成输出文件]");
            } else {
                System.out.println("\n合并成功！输出文件: " + plan.getOutputFile());
                System.out.println("提示：请在 Word 中打开输出文件，按 Ctrl+A 然后 F9 刷新目录（TOC）。");
            }

        } catch (ParseException e) {
            System.err.println("命令行参数解析错误: " + e.getMessage());
            HelpFormatter formatter = new HelpFormatter();
            formatter.printHelp("docx-section-merger", options, true);
            System.exit(1);
        } catch (Exception e) {
            LOG.error("合并失败", e);
            System.err.println("合并失败: " + e.getMessage());
            System.exit(1);
        }
    }

    /**
     * 构建命令行选项定义
     */
    private static Options buildOptions() {
        Options options = new Options();

        options.addOption(Option.builder("t")
            .longOpt("target")
            .hasArg()
            .argName("file")
            .desc("目标 .docx 文件路径")
            .build());

        options.addOption(Option.builder("o")
            .longOpt("output")
            .hasArg()
            .argName("file")
            .desc("输出 .docx 文件路径")
            .build());

        options.addOption(Option.builder()
            .longOpt("rules")
            .hasArg()
            .argName("rules")
            .desc("合并规则，格式: source.docx:1.1->3.1（多条用逗号分隔）")
            .build());

        options.addOption(Option.builder("d")
            .longOpt("dry-run")
            .desc("试运行，只打印计划不执行")
            .build());

        options.addOption(Option.builder("l")
            .longOpt("list-sections")
            .hasArg()
            .argName("file")
            .desc("列出文档的章节结构")
            .build());

        options.addOption(Option.builder("n")
            .longOpt("normalize")
            .hasArg()
            .argName("file")
            .desc("独立规范化文档（层级藏在展平 TOC 时），需配合 -o 指定输出")
            .build());

        options.addOption(Option.builder()
            .longOpt("normalize-sources")
            .desc("合并前先把每个源文档在内存中规范化（处理病理文档）")
            .build());

        options.addOption(Option.builder("h")
            .longOpt("help")
            .desc("显示帮助信息")
            .build());

        return options;
    }

    /**
     * 从命令行参数构建合并计划
     */
    private static MergePlan buildPlan(CommandLine cmd) {
        MergePlan plan = new MergePlan();
        plan.setTargetFile(Path.of(cmd.getOptionValue("t")));
        plan.setOutputFile(Path.of(cmd.getOptionValue("o")));

        // 解析合并规则（逗号分隔；每条可含源章节区间语法，如 3.1-3.8）
        String rulesStr = cmd.getOptionValue("rules");
        String[] ruleParts = rulesStr.split(",");
        for (String part : ruleParts) {
            String trimmed = part.trim();
            if (!trimmed.isEmpty()) {
                for (MergeRule r : MergeRule.parseList(trimmed)) {
                    plan.addRule(r);
                }
            }
        }

        if (plan.getRules().isEmpty()) {
            throw new IllegalArgumentException("至少需要一条合并规则");
        }

        return plan;
    }

    /**
     * 列出文档的章节结构
     */
    private static void listSections(String filePath) throws Exception {
        System.out.println("文档章节结构: " + filePath);
        System.out.println("================================");

        try (FileInputStream fis = new FileInputStream(filePath);
             XWPFDocument doc = new XWPFDocument(fis)) {
            SectionTreeBuilder.printTree(doc);
        }
    }

}
