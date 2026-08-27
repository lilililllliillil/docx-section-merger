package com.docxmerger.cases;

import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.FileOutputStream;
import java.nio.file.Path;
import java.util.concurrent.atomic.AtomicBoolean;

import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

/**
 * 验证 {@link MergeExecutor} 的取消支持：cancel=true 时在规则粒度提前返回且不写输出文件；
 * cancel=false 时正常执行并写入输出文件。
 */
public class MergeExecutorCancelTest {

    @TempDir Path tempDir;

    private Path writeDoc(String name, String... headings) throws Exception {
        Path p = tempDir.resolve(name);
        try (XWPFDocument doc = new XWPFDocument()) {
            for (String h : headings) {
                XWPFParagraph para = doc.createParagraph();
                para.setStyle("Heading1");
                para.createRun().setText(h);
            }
            try (FileOutputStream fos = new FileOutputStream(p.toFile())) {
                doc.write(fos);
            }
        }
        return p;
    }

    private MergePlan buildPlan(Path src, Path tgt, Path out) {
        MergePlan plan = new MergePlan();
        plan.setTargetFile(tgt);
        plan.setOutputFile(out);
        plan.setLintBeforeMerge(false);
        plan.setNormalizeSources(false);
        plan.addRule(new MergeRule(src, "1", "1", MergeRule.InsertMode.CHILD));
        plan.addRule(new MergeRule(src, "2", "1", MergeRule.InsertMode.CHILD));
        plan.addRule(new MergeRule(src, "3", "1", MergeRule.InsertMode.CHILD));
        return plan;
    }

    @Test
    public void cancelTrue_skipsExecution_noOutputFile() throws Exception {
        Path src = writeDoc("src.docx", "1. a", "2. b", "3. c");
        Path tgt = writeDoc("tgt.docx", "1. target");
        Path out = tempDir.resolve("out_cancel.docx");

        MergePlan plan = buildPlan(src, tgt, out);
        MergeExecutor.execute(plan, (d, t, m) -> {}, new AtomicBoolean(true));

        assertFalse(out.toFile().exists(), "取消后不应写入输出文件");
    }

    @Test
    public void cancelFalse_runsAndWritesOutput() throws Exception {
        Path src = writeDoc("src2.docx", "1. a", "2. b", "3. c");
        Path tgt = writeDoc("tgt2.docx", "1. target");
        Path out = tempDir.resolve("out_ok.docx");

        MergePlan plan = buildPlan(src, tgt, out);
        MergeExecutor.execute(plan, (d, t, m) -> {}, new AtomicBoolean(false));

        assertTrue(out.toFile().exists(), "未取消时应写入输出文件");
    }

    /**
     * 规则执行完成后、保存前取消：验证在重编号/保存检查点能正确停止，不写输出文件。
     */
    @Test
    public void cancelDuringExecution_beforeSave_noOutputFile() throws Exception {
        Path src = writeDoc("src3.docx", "1. a");
        Path tgt = writeDoc("tgt3.docx", "1. target");
        Path out = tempDir.resolve("out_mid_cancel.docx");

        MergePlan plan = new MergePlan();
        plan.setTargetFile(tgt);
        plan.setOutputFile(out);
        plan.setLintBeforeMerge(false);
        plan.setNormalizeSources(false);
        plan.addRule(new MergeRule(src, "1", "1", MergeRule.InsertMode.CHILD));

        AtomicBoolean cancel = new AtomicBoolean(false);
        MergeExecutor.execute(plan, (done, total, msg) -> {
            // 单条规则：done==1 表示规则已执行完，接下来进入重编号/保存阶段。
            // 在此处触发取消，验证保存前的检查点能拦截。
            if (done == 1 && msg.contains("已完成")) cancel.set(true);
        }, cancel);

        assertFalse(out.toFile().exists(), "规则完成后取消，不应写入输出文件");
    }
}
