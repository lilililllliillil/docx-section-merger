package com.docxmerger.model;

import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

/**
 * 合并计划 - 包含目标文件、输出文件和所有合并规则
 */
public class MergePlan {
    private Path targetFile;
    private Path outputFile;
    /** 合并规则列表（按顺序执行） */
    private final List<MergeRule> rules = new ArrayList<>();
    private boolean dryRun = false;
    /** 合并前是否先把每个源文档在内存中规范化（处理层级藏在展平 TOC 的病理文档） */
    private boolean normalizeSources = false;
    /** 合并前是否先对源文档做 lint 预检；发现误标正文标题时自动降级以避免章节膨胀 */
    private boolean lintBeforeMerge = false;

    public MergePlan() {}

    public MergePlan(Path targetFile, Path outputFile) {
        this.targetFile = targetFile;
        this.outputFile = outputFile;
    }

    public Path getTargetFile() { return targetFile; }
    public void setTargetFile(Path targetFile) { this.targetFile = targetFile; }

    public Path getOutputFile() { return outputFile; }
    public void setOutputFile(Path outputFile) { this.outputFile = outputFile; }

    public List<MergeRule> getRules() { return rules; }
    public void addRule(MergeRule rule) { rules.add(rule); }

    public boolean isDryRun() { return dryRun; }
    public void setDryRun(boolean dryRun) { this.dryRun = dryRun; }

    public boolean isNormalizeSources() { return normalizeSources; }
    public void setNormalizeSources(boolean normalizeSources) { this.normalizeSources = normalizeSources; }

    public boolean isLintBeforeMerge() { return lintBeforeMerge; }
    public void setLintBeforeMerge(boolean lintBeforeMerge) { this.lintBeforeMerge = lintBeforeMerge; }

    @Override
    public String toString() {
        StringBuilder sb = new StringBuilder();
        sb.append("合并计划:\n");
        sb.append("  目标文件: ").append(targetFile).append("\n");
        sb.append("  输出文件: ").append(outputFile).append("\n");
        sb.append("  试运行: ").append(dryRun ? "是" : "否").append("\n");
        sb.append("  合并前预检: ").append(lintBeforeMerge ? "是" : "否").append("\n");
        sb.append("  规则列表:\n");
        for (int i = 0; i < rules.size(); i++) {
            sb.append("    ").append(i + 1).append(". ").append(rules.get(i)).append("\n");
        }
        return sb.toString();
    }
}
