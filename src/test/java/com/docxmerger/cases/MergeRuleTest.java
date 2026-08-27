package com.docxmerger.cases;

import com.docxmerger.model.MergeRule;
import org.junit.jupiter.api.Test;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 合并规则解析测试
 */
public class MergeRuleTest {

    @Test
    public void testParseBasicRule() {
        MergeRule rule = MergeRule.parse("source.docx:1.1->3.1");
        assertEquals("source.docx", rule.getSourceFile().toString());
        assertEquals("1.1", rule.getSourceSection());
        assertEquals("3.1", rule.getTargetSection());
        assertEquals(MergeRule.InsertMode.CHILD, rule.getInsertMode(), "默认应为子目录模式");
    }

    @Test
    public void testParseChildRule() {
        MergeRule rule = MergeRule.parse("source.docx:1.1->3.1:child");
        assertEquals("1.1", rule.getSourceSection());
        assertEquals("3.1", rule.getTargetSection());
        assertEquals(MergeRule.InsertMode.CHILD, rule.getInsertMode());
    }

    @Test
    public void testParseSiblingRule() {
        MergeRule rule = MergeRule.parse("source.docx:1.1->3.1:sibling");
        assertEquals("1.1", rule.getSourceSection());
        assertEquals("3.1", rule.getTargetSection());
        assertEquals(MergeRule.InsertMode.SIBLING, rule.getInsertMode());
    }

    @Test
    public void testParseSiblingRuleCaseInsensitive() {
        MergeRule rule = MergeRule.parse("source.docx:1.1->3.1:SIBLING");
        assertEquals(MergeRule.InsertMode.SIBLING, rule.getInsertMode());
    }

    @Test
    public void testParseInvalidMode() {
        IllegalArgumentException exception = assertThrows(IllegalArgumentException.class, () -> {
            MergeRule.parse("source.docx:1.1->3.1:invalid");
        });
        assertTrue(exception.getMessage().contains("插入模式"));
    }

    @Test
    public void testParseMissingColon() {
        assertThrows(IllegalArgumentException.class, () -> {
            MergeRule.parse("source.docx1.1->3.1");
        });
    }

    @Test
    public void testParseMissingArrow() {
        assertThrows(IllegalArgumentException.class, () -> {
            MergeRule.parse("source.docx:1.1-3.1");
        });
    }

    @Test
    public void testToString() {
        MergeRule childRule = new MergeRule(
            java.nio.file.Path.of("test.docx"), "1.1", "2.1", MergeRule.InsertMode.CHILD);
        assertEquals("test.docx:1.1 -> 2.1", childRule.toString());

        MergeRule siblingRule = new MergeRule(
            java.nio.file.Path.of("test.docx"), "1.1", "2.1", MergeRule.InsertMode.SIBLING);
        assertEquals("test.docx:1.1 -> 2.1:sibling", siblingRule.toString());
    }

    @Test
    public void testExpandSectionRangeSingle() {
        // 单号原样返回，GUI 运行时对非区间规则不应被改变
        assertEquals(java.util.List.of("3.1"), MergeRule.expandSectionRange("3.1"));
        assertEquals(java.util.List.of("1"), MergeRule.expandSectionRange("1"));
    }

    @Test
    public void testExpandSectionRangeMultiLevel() {
        // 多级区间展开为升序编号列表（GUI 压缩存储的区间串由此还原为多条规则）
        assertEquals(java.util.List.of("3.1", "3.2", "3.3", "3.4"),
            MergeRule.expandSectionRange("3.1-3.4"));
    }

    @Test
    public void testExpandSectionRangeSingleLevel() {
        assertEquals(java.util.List.of("1", "2", "3"), MergeRule.expandSectionRange("1-3"));
    }

    @Test
    public void testExpandSectionRangeDeepPrefix() {
        // 与 GUI tryRangeNotation 生成的格式一致：prefix+a-prefix+b
        assertEquals(java.util.List.of("3.2.1.2.2.29", "3.2.1.2.2.30", "3.2.1.2.2.31",
            "3.2.1.2.2.32", "3.2.1.2.2.33"),
            MergeRule.expandSectionRange("3.2.1.2.2.29-3.2.1.2.2.33"));
    }
}
