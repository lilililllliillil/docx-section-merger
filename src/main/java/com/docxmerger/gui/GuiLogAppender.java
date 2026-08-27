package com.docxmerger.gui;

import ch.qos.logback.classic.spi.ILoggingEvent;
import ch.qos.logback.core.UnsynchronizedAppenderBase;
import javax.swing.JTextArea;
import javax.swing.SwingUtilities;
import java.text.SimpleDateFormat;
import java.util.Date;

/**
 * 自定义 logback appender：把引擎日志实时回显到 GUI 日志区（线程安全地切回 EDT）。
 */
public class GuiLogAppender extends UnsynchronizedAppenderBase<ILoggingEvent> {
    private final JTextArea area;

    public GuiLogAppender(JTextArea area) {
        this.area = area;
    }

    @Override
    protected void append(ILoggingEvent e) {
        String ts = new SimpleDateFormat("HH:mm:ss").format(new Date(e.getTimeStamp()));
        String line = "[" + ts + "] " + e.getLevel() + " " + e.getFormattedMessage();
        SwingUtilities.invokeLater(() -> {
            area.append(line + "\n");
            area.setCaretPosition(area.getDocument().getLength());
        });
    }
}
