package com.docxmerger.cases;

import com.docxmerger.lint.DocxNumberingValidator;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;

import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 跨平台双重编号校验回归测试（替代 Windows-only 的 probe_ascii.ps1 / Word COM 探针）。
 *
 * <p>直接打开 BigFileMergeSpecTest 的合并产物，用纯 Java（POI）校验：
 * 凡“文本含层级编号”的真实标题都已显式 numId=0 关闭样式自动编号（无双重编号），
 * 凡“文本不含编号”的真实标题都保留了样式自动编号（未被误写成 numId=0）。</p>
 *
 * <p>不依赖 Word、不依赖 243MB 源文件，轻量可跨平台运行（macOS / Linux 同此）。</p>
 */
public class NumberingValidatorTest {

    // 与 BigFileMergeSpecTest 相同的输出路径（相对项目根）
    private static final Path OUTPUT_PATH = Paths.get(
        "work/bigfile-merge-spec-2to4-v4.docx");

    @Test
    @DisplayName("合并产物无双重编号 / 无误伤自动编号（跨平台校验）")
    public void testMergedOutputNoDoubleNumbering() throws Exception {
        // 依赖 BigFileMergeSpecTest 先生成合并产物；产物不存在时跳过（不失败）
        org.junit.jupiter.api.Assumptions.assumeTrue(Files.isRegularFile(OUTPUT_PATH),
            "跳过：需要 BigFileMergeSpecTest 先生成合并产物: " + OUTPUT_PATH);

        try (XWPFDocument out = new XWPFDocument(OPCPackage.open(OUTPUT_PATH.toFile()))) {
            DocxNumberingValidator.Report r = DocxNumberingValidator.validate(out);
            System.out.println("[NumberingValidator] " + r);

            assertEquals(0, r.doubleRisk,
                "存在『文本含编号但未关闭样式自动编号』的双重编号风险段落，数量=" + r.doubleRisk);
            assertEquals(0, r.wronglyZeroed,
                "存在『文本无编号却被误写成 numId=0』而丢失自动编号的段落，数量=" + r.wronglyZeroed);
            assertTrue(r.realHeadings > 0, "产物中应有真实标题");
            System.out.println("[NumberingValidator] 双重编号校验通过 ✅");
        }
    }
}
