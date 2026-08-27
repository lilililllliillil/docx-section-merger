package com.docxmerger;

import java.nio.file.Files;
import java.nio.file.Path;

/**
 * 本机真实文档路径的统一入口（脱敏后源码中不再硬编码个人路径）。
 *
 * <p>依赖真实 .docx 的集成/诊断测试通过系统属性提供路径，例如：
 * <pre>
 *   mvn -o test -Dtest.doc3=C:/docs/3.docx -Dtest.doc4=C:/docs/4.docx
 * </pre>
 * 未提供（或文件不存在）时，相关测试自动跳过（见各测试类的 {@code @EnabledIf}）。
 */
public final class TestFiles {

    public static final String DOC1 = System.getProperty("test.doc1", "");
    public static final String DOC2 = System.getProperty("test.doc2", "");
    public static final String DOC3 = System.getProperty("test.doc3", "");
    public static final String DOC4 = System.getProperty("test.doc4", "");
    public static final String DOC5 = System.getProperty("test.doc5", "");

    private TestFiles() {
    }

    /** 本机是否提供了任一真实文档（供 @EnabledIf 条件启用依赖真实文件的测试）。 */
    public static boolean desktopDocsPresent() {
        return exists(DOC1) || exists(DOC2) || exists(DOC3)
                || exists(DOC4) || exists(DOC5);
    }

    /** 输出目录（默认 target/），诊断产物统一落在这里，不进入仓库。 */
    public static Path outputDir() {
        return Path.of(System.getProperty("test.outDir", "target"));
    }

    /** 指定名称的输出文件，如 TestFiles.output("TC01_child_h2_to_h1.docx")。 */
    public static Path output(String name) {
        return outputDir().resolve(name);
    }

    private static boolean exists(String p) {
        return p != null && !p.isEmpty() && Files.exists(Path.of(p));
    }
}
