package com.docxmerger.cases;

import com.docxmerger.model.MergeRule;
import org.junit.jupiter.api.Test;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

/**
 * {@link MergeRule#parseList(String)} 的区间语法单元测试（无需真实文档）。
 */
public class MergeRuleParseTest {

    @Test
    void rangeExpandsAndReverses() {
        List<MergeRule> rules = MergeRule.parseList("src.docx:3.1-3.8->2.2:sibling");
        assertEquals(8, rules.size(), "3.1-3.8 应展开为 8 条");
        // 逆序返回以保持插入后源文档原始顺序
        assertEquals("3.8", rules.get(0).getSourceSection());
        assertEquals("3.1", rules.get(rules.size() - 1).getSourceSection());
        for (MergeRule r : rules) {
            assertEquals("2.2", r.getTargetSection());
            assertEquals(MergeRule.InsertMode.SIBLING, r.getInsertMode());
        }
    }

    @Test
    void singleRuleUnchanged() {
        List<MergeRule> rules = MergeRule.parseList("src.docx:1.1->3.1");
        assertEquals(1, rules.size());
        assertEquals("1.1", rules.get(0).getSourceSection());
        assertEquals("3.1", rules.get(0).getTargetSection());
        assertEquals(MergeRule.InsertMode.CHILD, rules.get(0).getInsertMode());
    }

    @Test
    void topLevelRange() {
        List<MergeRule> rules = MergeRule.parseList("src.docx:1-3->2:sibling");
        assertEquals(3, rules.size());
        assertEquals("3", rules.get(0).getSourceSection());
        assertEquals("1", rules.get(2).getSourceSection());
    }

    @Test
    void rangeWithChildMode() {
        List<MergeRule> rules = MergeRule.parseList("src.docx:2.1-2.3->1:child");
        assertEquals(3, rules.size());
        assertEquals("2.3", rules.get(0).getSourceSection());
        assertEquals("2.1", rules.get(2).getSourceSection());
        assertEquals(MergeRule.InsertMode.CHILD, rules.get(0).getInsertMode());
    }

    @Test
    void invalidRangePrefixThrows() {
        assertThrows(IllegalArgumentException.class,
            () -> MergeRule.parseList("src.docx:3.1-4.2->2.2:sibling"));
    }

    @Test
    void reversedRangeThrows() {
        assertThrows(IllegalArgumentException.class,
            () -> MergeRule.parseList("src.docx:3.8-3.1->2.2:sibling"));
    }
}
