package com.docxmerger.util;

import java.nio.file.Files;
import java.nio.file.Path;

/**
 * 测试产物统一输出工具。
 *
 * 所有"测试类生成的文件"（合并结果 docx、规范化中间产物、结构树 txt 等）统一落盘到
 * 项目根下的固定目录 {@code work/test-output/<测试类名>/<功能名>}，便于人工在
 * Word/WPS 中复检，而不是散落在临时目录（运行后即被删除）或项目根目录。
 *
 * 命名规则：文件名直接使用测试方法名（即"测试功能"），例如
 *   work/test-output/RealDocContentMergeTest/S5_merged.docx
 *   work/test-output/MergeOrderEdgeTest/EDGE_merged.docx
 */
public final class TestOutput {

    private TestOutput() {}

    /** 固定产物根目录：项目根/work/test-output（相对路径，运行时需从项目根目录启动 JVM） */
    public static final Path ROOT = Path.of("work", "test-output");

    /** 返回 <ROOT>/<className>/<name>，并确保父目录存在（name 末尾不加 .docx） */
    public static Path file(String className, String name) throws Exception {
        Path dir = ROOT.resolve(className);
        Files.createDirectories(dir);
        return dir.resolve(name);
    }

    /** 同 {@link #file}，若 name 不以 .docx 结尾则自动补上 */
    public static Path doc(String className, String name) throws Exception {
        return file(className, name.endsWith(".docx") ? name : name + ".docx");
    }
}
