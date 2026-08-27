package com.docxmerger.gui;

import org.junit.jupiter.api.Test;

import java.util.Arrays;
import java.util.Collections;
import java.util.List;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;

/**
 * 区间规则相关工具方法的回归测试：覆盖编号比较器对区间串的支持、以及区间扩展合并。
 */
public class MergeGuiAppRangeTest {

    @Test
    public void sectionKey_parsesPlainNumber() {
        assertArrayEquals(new int[]{3, 2, 1, 2, 2, 30}, MergeGuiApp.sectionKey("3.2.1.2.2.30"));
    }

    @Test
    public void sectionKey_usesRangeStart() {
        // 区间串取“-”之前的起点作为排序键，避免 Integer.parseInt("30-3") 崩溃。
        assertArrayEquals(new int[]{3, 2, 1, 2, 2, 30},
            MergeGuiApp.sectionKey("3.2.1.2.2.30-3.2.1.2.2.31"));
    }

    @Test
    public void sectionKey_plainSingleLevel() {
        assertArrayEquals(new int[]{30}, MergeGuiApp.sectionKey("30"));
        assertArrayEquals(new int[]{30}, MergeGuiApp.sectionKey("30-31"));
    }

    @Test
    public void sectionComparator_sortsRangeAndPlainNumber() {
        List<String> nums = Arrays.asList("32", "30-31", "3.2.1.2.2.30-3.2.1.2.2.31", "3.2.1.2.2.32");
        Collections.sort(nums, MergeGuiApp.SECTION_CMP);
        assertEquals(Arrays.asList(
            "3.2.1.2.2.30-3.2.1.2.2.31",
            "3.2.1.2.2.32",
            "30-31",
            "32"), nums);
    }

    @Test
    public void extendRange_singleLevel() {
        assertEquals("30-32", MergeGuiApp.extendRange("30-31", "32"));
        assertEquals("30-31", MergeGuiApp.extendRange("30", "31"));
    }

    @Test
    public void extendRange_multiLevel() {
        assertEquals("3.2.1.2.2.30-3.2.1.2.2.33",
            MergeGuiApp.extendRange("3.2.1.2.2.30-3.2.1.2.2.31", "3.2.1.2.2.32-3.2.1.2.2.33"));
    }
}
