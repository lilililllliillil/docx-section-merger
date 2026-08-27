package com.docxmerger.model;

import org.junit.jupiter.api.Test;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 回归测试：rules 字符串中 Windows 盘符冒号（如 {@code C:}）不能被当成
 * "路径:章节" 的分隔符。这条路径是 MCP / qoder 传桌面绝对路径
 * （{@code C:/docs/4.docx:3.3->2.3:sibling}）时的真实场景。
 */
public class MergeRuleDriveLetterTest {

    @Test
    void parseList_driveLetter_sourcePath() {
        List<MergeRule> rules = MergeRule.parseList(
                "C:/docs/4.docx:3.3->2.3:sibling");
        assertEquals(1, rules.size());
        MergeRule r = rules.get(0);
        assertEquals("4.docx", r.getSourceFile().getFileName().toString());
        assertEquals("3.3", r.getSourceSection());
        assertEquals("2.3", r.getTargetSection());
        assertEquals(MergeRule.InsertMode.SIBLING, r.getInsertMode());
    }

    @Test
    void parseList_driveLetter_withRange() {
        // 盘符路径 + 源章节区间：应展开为 3 条，逆序返回
        List<MergeRule> rules = MergeRule.parseList(
                "C:/a/b/2.docx:3.1-3.3->5:child");
        assertEquals(3, rules.size());
        // 逆序：3.3, 3.2, 3.1
        assertEquals("3.3", rules.get(0).getSourceSection());
        assertEquals("3.1", rules.get(2).getSourceSection());
        assertEquals("5", rules.get(0).getTargetSection());
        assertEquals(MergeRule.InsertMode.CHILD, rules.get(0).getInsertMode());
        assertEquals("2.docx", rules.get(0).getSourceFile().getFileName().toString());
    }

    @Test
    void parseList_backwardCompat_relativePath() {
        // 非盘符相对路径行为不变
        List<MergeRule> rules = MergeRule.parseList("fixtures/2.docx:3.1->2.2:sibling");
        assertEquals(1, rules.size());
        MergeRule r = rules.get(0);
        assertEquals("2.docx", r.getSourceFile().getFileName().toString());
        assertEquals("3.1", r.getSourceSection());
        assertEquals("2.2", r.getTargetSection());
        assertEquals(MergeRule.InsertMode.SIBLING, r.getInsertMode());
    }

    @Test
    void parseList_backslashPath_normalized() {
        // 反斜杠路径（qoder 在 Windows 上可能生成）：拆分冒号仍应跳过盘符
        List<MergeRule> rules = MergeRule.parseList(
                "C:\\docs\\4.docx:3.3->2.3:sibling".replace('\\', '/'));
        assertEquals(1, rules.size());
        assertEquals("4.docx", rules.get(0).getSourceFile().getFileName().toString());
        assertEquals("3.3", rules.get(0).getSourceSection());
    }
}
