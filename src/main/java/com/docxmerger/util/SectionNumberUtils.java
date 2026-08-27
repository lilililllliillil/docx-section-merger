package com.docxmerger.util;

/**
 * 章节编号工具类 - 解析和操作章节编号字符串
 */
public final class SectionNumberUtils {
    private SectionNumberUtils() {}

    /**
     * 将 "1.2.3" 解析为 [1, 2, 3]
     */
    public static int[] parse(String number) {
        if (number == null || number.isEmpty()) return new int[0];
        String[] parts = number.split("\\.");
        int[] result = new int[parts.length];
        for (int i = 0; i < parts.length; i++) {
            result[i] = Integer.parseInt(parts[i].trim());
        }
        return result;
    }

    /**
     * 将 [1, 2, 3] 格式化为 "1.2.3"
     */
    public static String format(int[] components) {
        if (components == null || components.length == 0) return "";
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < components.length; i++) {
            if (i > 0) sb.append('.');
            sb.append(components[i]);
        }
        return sb.toString();
    }

    /**
     * 替换章节编号前缀
     * 例如: replacePrefix("1.1.2", "1.1", "3.1") => "3.1.2"
     */
    public static String replacePrefix(String oldNumber, String oldParent, String newParent) {
        if (oldNumber.equals(oldParent)) return newParent;
        if (oldNumber.startsWith(oldParent + ".")) {
            String suffix = oldNumber.substring(oldParent.length());
            return newParent + suffix;
        }
        return oldNumber;
    }

    /**
     * 获取章节编号的层级深度
     * "1.2.3" 的层级为 3
     */
    public static int level(String number) {
        if (number == null || number.isEmpty()) return 0;
        return parse(number).length;
    }

    /**
     * 获取父章节编号
     * "1.2.3" -> "1.2", "1" -> ""
     */
    public static String parent(String number) {
        if (number == null || number.isEmpty()) return "";
        int lastDot = number.lastIndexOf('.');
        return lastDot < 0 ? "" : number.substring(0, lastDot);
    }

    /**
     * 判断 ancestor 是否为 descendant 的祖先章节
     * isAncestor("1", "1.2.3") => true
     */
    public static boolean isAncestor(String ancestor, String descendant) {
        if (ancestor == null || ancestor.isEmpty()) return true;
        if (descendant == null || descendant.isEmpty()) return false;
        return descendant.startsWith(ancestor + ".");
    }
}
