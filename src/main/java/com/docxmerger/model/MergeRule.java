package com.docxmerger.model;

import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * 合并规则 - 描述一条"将源文件的某章节插入目标文件某章节"的指令
 */
public class MergeRule {
    /** 插入模式：作为子目录或同级目录 */
    public enum InsertMode {
        /** 作为目标章节的子章节（变子目录） */
        CHILD,
        /** 作为目标章节的同级章节（同级目录） */
        SIBLING
    }

    /** 源文件路径 */
    private final Path sourceFile;
    /** 源章节编号，如 "1.1" */
    private final String sourceSection;
    /** 目标章节编号，如 "3.1" */
    private final String targetSection;
    /** 插入模式：子目录或同级目录，默认为 CHILD */
    private InsertMode insertMode = InsertMode.CHILD;

    public MergeRule(Path sourceFile, String sourceSection, String targetSection) {
        this.sourceFile = sourceFile;
        this.sourceSection = sourceSection;
        this.targetSection = targetSection;
    }

    public MergeRule(Path sourceFile, String sourceSection, String targetSection, InsertMode insertMode) {
        this.sourceFile = sourceFile;
        this.sourceSection = sourceSection;
        this.targetSection = targetSection;
        this.insertMode = insertMode;
    }

    public Path getSourceFile() { return sourceFile; }
    public String getSourceSection() { return sourceSection; }
    public String getTargetSection() { return targetSection; }
    public InsertMode getInsertMode() { return insertMode; }
    public void setInsertMode(InsertMode insertMode) { this.insertMode = insertMode; }

    /**
     * 从字符串解析合并规则
     * 格式：source.docx:1.1->3.1 或 source.docx:1.1->3.1:child 或 source.docx:1.1->3.1:sibling
     */
    public static MergeRule parse(String ruleStr) {
        int colonIdx = indexOfPathSectionColon(ruleStr);
        if (colonIdx < 0) {
            throw new IllegalArgumentException(
                "无效的合并规则格式（缺少'路径:章节'分隔符）: " + ruleStr + "\n正确格式: source.docx:1.1->3.1[:child|:sibling]");
        }
        String sourceFile = ruleStr.substring(0, colonIdx).trim();
        String rest = ruleStr.substring(colonIdx + 1).trim();

        int arrowIdx = rest.indexOf("->");
        if (arrowIdx < 0) {
            throw new IllegalArgumentException(
                "无效的合并规则格式（缺少'->'）: " + ruleStr + "\n正确格式: source.docx:1.1->3.1[:child|:sibling]");
        }
        String sourceSection = rest.substring(0, arrowIdx).trim();
        String targetPart = rest.substring(arrowIdx + 2).trim();

        // 解析目标章节和可选的插入模式
        String targetSection;
        InsertMode insertMode = InsertMode.CHILD;
        int modeIdx = targetPart.lastIndexOf(':');
        if (modeIdx > 0) {
            targetSection = targetPart.substring(0, modeIdx).trim();
            String modeStr = targetPart.substring(modeIdx + 1).trim().toLowerCase();
            if (modeStr.equals("sibling")) {
                insertMode = InsertMode.SIBLING;
            } else if (!modeStr.equals("child")) {
                throw new IllegalArgumentException(
                    "无效的插入模式 '" + modeStr + "'，应为 'child' 或 'sibling': " + ruleStr);
            }
        } else {
            targetSection = targetPart;
        }

        if (sourceFile.isEmpty() || sourceSection.isEmpty() || targetSection.isEmpty()) {
            throw new IllegalArgumentException("合并规则的各部分不能为空: " + ruleStr);
        }

        return new MergeRule(Path.of(sourceFile), sourceSection, targetSection, insertMode);
    }

    /**
     * 解析一条规则字符串，支持源章节"区间"语法（如 {@code 3.1-3.8}）一键展开为多章插入。
     *
     * <p>示例：{@code src.docx:3.1-3.8->2.2:sibling} 会展开为 8 条规则。
     * 展开后的规则按<b>逆序</b>返回，以保证多章节插入到同一锚点时仍保持源文档的原始顺序
     * （同级/变子目录插入到同一锚点时，后插入的会叠在前一次之前，逆序写入可还原正序）。
     *
     * <p>区间仅在<b>源章节</b>上支持；目标章节仍须为单一编号。区间要求前缀一致
     * （如 {@code 3.1-3.8} 或 {@code 1-3}），仅末段递增。若区间中有编号在源文档不存在，
     * 对应的子规则在 {@code MergeExecutor} 执行时会被安全跳过（见 warn 日志）。
     *
     * @return 展开后（可能多条）的合并规则列表
     */
    public static List<MergeRule> parseList(String ruleStr) {
        int colonIdx = indexOfPathSectionColon(ruleStr);
        if (colonIdx < 0) {
            throw new IllegalArgumentException(
                "无效的合并规则格式（缺少'路径:章节'分隔符）: " + ruleStr + "\n正确格式: source.docx:1.1->3.1[:child|:sibling] 或 source.docx:1.1-1.3->3.1:sibling");
        }
        String sourceFile = ruleStr.substring(0, colonIdx).trim();
        String rest = ruleStr.substring(colonIdx + 1).trim();

        int arrowIdx = rest.indexOf("->");
        if (arrowIdx < 0) {
            throw new IllegalArgumentException(
                "无效的合并规则格式（缺少'->'）: " + ruleStr + "\n正确格式: source.docx:1.1->3.1[:child|:sibling] 或 source.docx:1.1-1.3->3.1:sibling");
        }
        String sourceSection = rest.substring(0, arrowIdx).trim();
        String targetPart = rest.substring(arrowIdx + 2).trim();

        String targetSection;
        InsertMode insertMode = InsertMode.CHILD;
        int modeIdx = targetPart.lastIndexOf(':');
        if (modeIdx > 0) {
            targetSection = targetPart.substring(0, modeIdx).trim();
            String modeStr = targetPart.substring(modeIdx + 1).trim().toLowerCase();
            if (modeStr.equals("sibling")) {
                insertMode = InsertMode.SIBLING;
            } else if (!modeStr.equals("child")) {
                throw new IllegalArgumentException(
                    "无效的插入模式 '" + modeStr + "'，应为 'child' 或 'sibling': " + ruleStr);
            }
        } else {
            targetSection = targetPart;
        }

        if (sourceFile.isEmpty() || sourceSection.isEmpty() || targetSection.isEmpty()) {
            throw new IllegalArgumentException("合并规则的各部分不能为空: " + ruleStr);
        }

        if (isRange(sourceSection)) {
            List<String> nums = expandRange(sourceSection);
            List<MergeRule> rules = new ArrayList<>();
            for (String n : nums) {
                rules.add(new MergeRule(Path.of(sourceFile), n, targetSection, insertMode));
            }
            Collections.reverse(rules); // 保持源文档原始顺序
            return rules;
        }
        return List.of(new MergeRule(Path.of(sourceFile), sourceSection, targetSection, insertMode));
    }

    /**
     * 定位"路径"与"章节编号"之间的冒号分隔符。
     *
     * <p>规则形如 {@code path:section}。Windows 绝对路径以盘符冒号开头
     * （如 {@code C:/Users/.../4.docx}），该冒号必须跳过；真正分隔路径与章节的
     * 冒号其后紧跟数字（章节号首字符必为数字）。故返回第一个"后接数字"的冒号下标。
     *
     * <p>无盘符的普通路径（如 {@code a/b/4.docx:3.1}）同样适用：冒号后接 '3'（数字）即命中。
     */
    private static int indexOfPathSectionColon(String s) {
        int idx = -1;
        while ((idx = s.indexOf(':', idx + 1)) >= 0) {
            if (idx + 1 < s.length() && Character.isDigit(s.charAt(idx + 1))) {
                return idx;
            }
        }
        return -1;
    }

    /** 判断 sourceSection 是否为区间语法（形如 {@code A-B}，A/B 均为合法章节编号）。 */
    private static boolean isRange(String s) {
        int dash = s.indexOf('-');
        if (dash <= 0 || dash == s.length() - 1) return false;
        return isSectionNumber(s.substring(0, dash)) && isSectionNumber(s.substring(dash + 1));
    }

    /** 章节编号：由数字与点组成，如 {@code 3}、{@code 3.1}、{@code 3.10}。 */
    private static boolean isSectionNumber(String s) {
        if (s.isEmpty()) return false;
        for (char c : s.toCharArray()) {
            if (c != '.' && !Character.isDigit(c)) return false;
        }
        return true;
    }

    /** 把 {@code A-B} 展开为 [A, A+1, ..., B]，要求前缀一致、仅末段递增。 */
    private static List<String> expandRange(String range) {
        int dash = range.indexOf('-');
        String[] ap = range.substring(0, dash).split("\\.");
        String[] bp = range.substring(dash + 1).split("\\.");
        if (ap.length != bp.length) {
            throw new IllegalArgumentException("区间前缀必须一致（层级数相同）: " + range);
        }
        for (int i = 0; i < ap.length - 1; i++) {
            if (!ap[i].equals(bp[i])) {
                throw new IllegalArgumentException("区间前缀必须一致: " + range);
            }
        }
        int start = Integer.parseInt(ap[ap.length - 1]);
        int end = Integer.parseInt(bp[bp.length - 1]);
        if (end < start) {
            throw new IllegalArgumentException("区间结束编号须大于等于起始编号: " + range);
        }
        StringBuilder prefix = new StringBuilder();
        for (int i = 0; i < ap.length - 1; i++) prefix.append(ap[i]).append('.');
        List<String> out = new ArrayList<>();
        for (int i = start; i <= end; i++) out.add(prefix.toString() + i);
        return out;
    }

    @Override
    public String toString() {
        String modeStr = insertMode == InsertMode.SIBLING ? ":sibling" : "";
        return sourceFile.getFileName() + ":" + sourceSection + " -> " + targetSection + modeStr;
    }

    /**
     * 把源章节编号展开为单个编号列表：若为区间语法（{@code A-B}，A/B 合法章节编号），
     * 则展开为 [A, A+1, ..., B]；否则原样返回 [sourceSection]。供上层（GUI 运行时）把
     * 界面上压缩存储的区间规则还原为多条独立规则，避免把区间串当作字面章节号导致定位失败。
     */
    public static List<String> expandSectionRange(String sourceSection) {
        if (!isRange(sourceSection)) return List.of(sourceSection);
        return expandRange(sourceSection);
    }
}
