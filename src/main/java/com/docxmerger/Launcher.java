package com.docxmerger;

import com.docxmerger.gui.MergeGuiApp;

/**
 * 统一入口（作为可分发 uber-jar 的 Main-Class）。
 *
 * 行为：
 * - 无参数           -> 启动桌面 GUI（Swing）。
 * - 带任意参数       -> 委托给命令行入口 DocxMergerApp（如 --list-sections / --normalize / -t -o --rules）。
 *
 * 这样单个跨平台 jar 既是图形界面工具，也是命令行工具：
 *   java -jar docx-section-merger-gui.jar                 # 打开 GUI
 *   java -jar docx-section-merger-gui.jar --list-sections a.docx   # 命令行
 */
public final class Launcher {
    private Launcher() {}

    public static void main(String[] args) {
        if (args != null && args.length > 0) {
            DocxMergerApp.main(args);
        } else {
            MergeGuiApp.main(new String[0]);
        }
    }
}
