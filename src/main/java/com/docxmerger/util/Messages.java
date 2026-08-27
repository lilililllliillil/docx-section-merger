package com.docxmerger.util;

import java.text.MessageFormat;
import java.util.Locale;
import java.util.MissingResourceException;
import java.util.ResourceBundle;

/**
 * 多语言（i18n）消息工具：基于 {@link ResourceBundle} 加载 {@code i18n/messages} 资源包，
 * 支持运行时切换语言（GUI 菜单「语言/Language」）。
 *
 * <p>资源文件位于 {@code src/main/resources/i18n/}：
 * <ul>
 *   <li>{@code messages.properties} —— 默认（英文兜底）</li>
 *   <li>{@code messages_zh_CN.properties} —— 简体中文</li>
 *   <li>{@code messages_en.properties} —— 英文</li>
 * </ul>
 * 未命中的 key 原样返回（便于尽早发现遗漏）。
 */
public final class Messages {

    private static Locale locale = Locale.getDefault();
    private static ResourceBundle bundle;

    static {
        reload();
    }

    private Messages() {
    }

    public static synchronized void setLocale(Locale l) {
        locale = (l == null ? Locale.getDefault() : l);
        reload();
    }

    public static synchronized Locale getLocale() {
        return locale;
    }

    /** 取消息文本；key 不存在时原样返回 key。 */
    public static synchronized String get(String key) {
        try {
            return bundle.getString(key);
        } catch (MissingResourceException e) {
            return key;
        }
    }

    /** 取带占位符的消息文本，如 Messages.get("merge.done", n, s, mb)。 */
    public static synchronized String get(String key, Object... args) {
        return MessageFormat.format(get(key), args);
    }

    private static void reload() {
        try {
            bundle = ResourceBundle.getBundle("i18n.messages", locale,
                    Messages.class.getClassLoader());
        } catch (MissingResourceException e) {
            // 极端兜底：资源缺失时不至于崩，直接返回 key
            bundle = ResourceBundle.getBundle("i18n.messages", Locale.ROOT,
                    Messages.class.getClassLoader());
        }
    }
}
