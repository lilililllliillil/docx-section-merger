package com.docxmerger.gui;

import com.docxmerger.util.Messages;

import javax.swing.*;
import javax.swing.table.TableCellEditor;
import javax.swing.table.TableCellRenderer;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.util.function.Consumer;

/**
 * 表格按钮列：在指定列渲染一个「删除」按钮，点击后回调 onDelete(row)。
 */
public class ButtonColumn extends AbstractCellEditor implements TableCellRenderer, TableCellEditor {
    private final JButton renderBtn = new JButton(Messages.get("rules.delete"));
    private final JButton editBtn = new JButton(Messages.get("rules.delete"));
    private final Consumer<Integer> onDelete;
    private int row;

    public ButtonColumn(JTable table, int column, Consumer<Integer> onDelete) {
        this.onDelete = onDelete;
        renderBtn.setMargin(new Insets(0, 0, 0, 0));
        editBtn.setMargin(new Insets(0, 0, 0, 0));
        editBtn.setFocusPainted(false);
        editBtn.addActionListener((ActionEvent e) -> {
            fireEditingStopped();
            if (row >= 0) onDelete.accept(row);
        });
        table.getColumnModel().getColumn(column).setCellRenderer(this);
        table.getColumnModel().getColumn(column).setCellEditor(this);
    }

    @Override
    public Component getTableCellRendererComponent(JTable t, Object v, boolean sel, boolean foc, int r, int c) {
        return renderBtn;
    }

    @Override
    public Component getTableCellEditorComponent(JTable t, Object v, boolean sel, int r, int c) {
        row = r;
        return editBtn;
    }

    @Override
    public Object getCellEditorValue() {
        return Messages.get("rules.delete");
    }
}
