package com.docxmerger.cases;

import org.junit.jupiter.api.Test;

import java.lang.reflect.Method;

import static org.junit.jupiter.api.Assertions.*;

/**
 * 验证 TOC 解析新增的"仅章号+标题、无页码后缀"兜底（TOC_NUMERIC_PLAIN）。
 * 直接调用 DocxNormalizer.parseTocEntry 与 StreamingSourceExtractor.streamingParseTocEntry
 * （私有静态方法，用反射测试，避免暴露内部 API）。
 */
public class TocPlainNumberTest {

    @Test
    void domPlainNumberNoPageSuffix() throws Exception {
        Method m = parseMethod("com.docxmerger.normalizer.DocxNormalizer", "parseTocEntry");
        // 无页码后缀（粘连 / 有空格 两种写法都应命中）
        assertNum(m, "2.修改历史", "2", "修改历史");
        assertNum(m, "2. 修改历史", "2", "修改历史");
        assertNum(m, "3.10.运行环境设计", "3.10", "运行环境设计");
        // 带页码的条目必须仍被精确模式先行命中（页码被剥离，不被 PLAIN 抢）
        assertNum(m, "3.10. 运行环境设计\t76", "3.10", "运行环境设计");
        assertNum(m, "2.1. 项目建设目标5", "2.1", "项目建设目标");
        // 无前导编号的条目不应误解析
        assertNull(m.invoke(null, "引言"));
        // 中文章
        assertNum(m, "第一章 引言\t4", "1", "引言");
    }

    @Test
    void streamingAlignsWithDom() throws Exception {
        Method m = parseMethod("com.docxmerger.extractor.StreamingSourceExtractor", "streamingParseTocEntry");
        assertNum(m, "2.修改历史", "2", "修改历史");
        assertNum(m, "3.10. 运行环境设计\t76", "3.10", "运行环境设计");
        assertNull(m.invoke(null, "引言"));
        assertNum(m, "第一章 引言\t4", "1", "引言");
    }

    private static Method parseMethod(String clazz, String name) throws Exception {
        Method m = Class.forName(clazz).getDeclaredMethod(name, String.class);
        m.setAccessible(true);
        return m;
    }

    private static void assertNum(Method m, String text, String expNum, String expTitle) throws Exception {
        Object hit = m.invoke(null, text);
        assertNotNull(hit, "应解析: " + text);
        assertEquals(expNum, field(hit, "number"), "number of: " + text);
        assertEquals(expTitle, field(hit, "title"), "title of: " + text);
    }

    private static String field(Object o, String name) throws Exception {
        java.lang.reflect.Field f = o.getClass().getDeclaredField(name);
        f.setAccessible(true);
        return (String) f.get(o);
    }
}
