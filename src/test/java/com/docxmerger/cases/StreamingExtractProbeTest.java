package com.docxmerger.cases;
import com.docxmerger.TestFiles;
import org.junit.jupiter.api.condition.EnabledIf;

import com.docxmerger.extractor.StreamingSourceExtractor;
import com.docxmerger.model.SectionNode;
import com.docxmerger.parser.SectionTreeBuilder;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Assumptions;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.Timeout;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileInputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.*;
import java.util.concurrent.TimeUnit;
import java.util.concurrent.atomic.AtomicLong;

import static org.junit.jupiter.api.Assertions.*;

/**
 * Phase0 探针：验证"流式源章节抽取"相对"整篇 XWPFDocument 打开"的收益。
 *
 * <p>在真实 243MB 源（桌面 2.docx）上：
 * <ul>
 *   <li><b>基线</b>：{@code new XWPFDocument(fis)} 整篇打开 + 建章节树 + 定位 3 个目标章节 + getAllElements；</li>
 *   <li><b>流式</b>：{@code StreamingSourceExtractor.extractSections} 一次性定位+抽取 + 逐片段建树 + 定位 + getAllElements；</li>
 * </ul>
 * 分别测量耗时与<b>峰值堆</b>（后台采样线程），并断言每个目标章节在两种方式下 getAllElements 数量一致
 * （即流式物化的片段与整篇定位到的章节内容等价）。</p>
 *
 * <p>核心结论预期：流式路径<b>不构建整篇 DOM</b>，峰值堆从 ~1.9GB 降到片段级（数十 MB），
 * 而耗时与"整篇打开一次"相当或更优（两次顺序扫描 vs 一次全量 DOM 构建）。</p>
 */
@EnabledIf("com.docxmerger.TestFiles#desktopDocsPresent")
public class StreamingExtractProbeTest {

    private static final Path DESKTOP_2 = Paths.get(TestFiles.DOC2);
    private static final List<String> TARGETS = Arrays.asList("3.1.1.2.1", "3.1.1.2.4", "3.2.1.2.1.6.1");

    static {
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024);
    }

    @Test
    @Timeout(value = 20, unit = TimeUnit.MINUTES)
    @DisplayName("Phase0 探针：流式抽取 vs 整篇打开（耗时/峰值堆/章节一致性）")
    public void probeStreamingVsFull(@TempDir Path tempDir) throws Exception {
        Assumptions.assumeTrue(Files.isRegularFile(DESKTOP_2), "需要桌面 2.docx（243MB 源）: " + DESKTOP_2);

        // ========== 流式：先跑（干净堆，避免基线 3.2GB DOM 残留污染峰值采样）==========
        System.gc();
        Thread.sleep(200);
        PeakSampler streamSampler = new PeakSampler();
        long streamT0 = System.currentTimeMillis();
        Map<String, Integer> streamCounts = new LinkedHashMap<>();
        streamSampler.start(); // 在抽取前启动，覆盖 StAX 扫描峰值
        Map<String, XWPFDocument> docs = StreamingSourceExtractor.extractSections(DESKTOP_2, TARGETS);
        try {
            for (String t : TARGETS) {
                XWPFDocument frag = docs.get(t);
                assertNotNull(frag, "[流式] 未物化章节 " + t);
                // 片段 body 元素 == 目标章节（标题+子孙）子树，与整篇树上该节点 getAllElements 对应
                streamCounts.put(t, frag.getBodyElements().size());
            }
        } finally {
            streamSampler.stop();
            for (XWPFDocument d : docs.values()) {
                try { if (d != null) d.close(); } catch (Exception ignore) {}
            }
        }
        long streamMs = System.currentTimeMillis() - streamT0;
        long streamPeak = streamSampler.maxUsed();

        // ========== 基线：整篇打开 ==========
        System.gc();
        Thread.sleep(200);
        PeakSampler fullSampler = new PeakSampler();
        long fullT0 = System.currentTimeMillis();
        Map<String, Integer> fullCounts;
        try (XWPFDocument full = new XWPFDocument(new FileInputStream(DESKTOP_2.toFile()))) {
            fullSampler.start();
            SectionNode fullRoot = SectionTreeBuilder.build(full);
            fullCounts = new LinkedHashMap<>();
            for (String t : TARGETS) {
                SectionNode n = fullRoot.findByNumber(t);
                assertNotNull(n, "[基线] 整篇未找到章节 " + t);
                fullCounts.put(t, n.getAllElements().size());
            }
            fullSampler.stop();
        }
        long fullMs = System.currentTimeMillis() - fullT0;
        long fullPeak = fullSampler.maxUsed();

        // ========== 报告 ==========
        System.out.println("\n================ Phase0 探针结果 ================");
        System.out.printf("源文件: %s (%.0f MB)%n", DESKTOP_2, Files.size(DESKTOP_2) / 1e6);
        System.out.printf("目标章节: %s%n", TARGETS);
        System.out.printf("  [基线 整篇打开] 耗时=%d ms (%.2f s), 峰值堆=%.1f MB%n",
                fullMs, fullMs / 1000.0, fullPeak / 1e6);
        System.out.printf("  [流式 抽取]   耗时=%d ms (%.2f s), 峰值堆=%.1f MB%n",
                streamMs, streamMs / 1000.0, streamPeak / 1e6);
        double peakReducePct = fullPeak > 0 ? (1 - (double) streamPeak / fullPeak) * 100 : 0;
        System.out.printf("  => 峰值堆下降 %.1f%% （%.0f MB -> %.0f MB）%n",
                peakReducePct, fullPeak / 1e6, streamPeak / 1e6);
        System.out.println("  章节 getAllElements 数量对照:");
        for (String t : TARGETS) {
            int fc = fullCounts.getOrDefault(t, -1);
            int sc = streamCounts.getOrDefault(t, -1);
            System.out.printf("    %s: 基线=%d, 流式=%d %s%n", t, fc, sc,
                    (fc == sc ? "✓一致" : "✗不一致"));
            assertEquals(fc, sc, "章节 " + t + " 流式与基线元素数量不一致");
        }
        System.out.println("================================================\n");

        // 关键断言：流式峰值堆应显著低于整篇（至少降一个数量级的一部分）
        assertTrue(streamPeak < fullPeak,
                "流式峰值堆应低于整篇打开: 流式=" + streamPeak + " 整篇=" + fullPeak);
    }

    /** 后台采样线程：在测试块执行期间周期性采样已用堆，记录最大值（峰值代理） */
    private static final class PeakSampler {
        private final Runtime rt = Runtime.getRuntime();
        private final AtomicLong maxUsed = new AtomicLong(0);
        private volatile boolean running = false;
        private Thread thread;

        void start() {
            maxUsed.set(0);
            running = true;
            thread = new Thread(() -> {
                while (running) {
                    long used = rt.totalMemory() - rt.freeMemory();
                    long cur;
                    do { cur = maxUsed.get(); } while (cur < used && !maxUsed.compareAndSet(cur, used));
                    try { Thread.sleep(5); } catch (InterruptedException e) { break; }
                }
            }, "peak-sampler");
            thread.setDaemon(true);
            thread.start();
        }

        void stop() {
            running = false;
            if (thread != null) {
                try { thread.join(2000); } catch (InterruptedException ignore) {}
            }
        }

        long maxUsed() { return maxUsed.get(); }
    }
}
