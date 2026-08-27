package com.docxmerger.gui;

import com.docxmerger.lint.DocxLinter;
import com.docxmerger.lint.LintFinding;
import com.docxmerger.model.MergePlan;
import com.docxmerger.model.MergeRule;
import com.docxmerger.model.SectionNode;
import com.docxmerger.merger.MergeExecutor;
import com.docxmerger.normalizer.DocxNormalizer;
import com.docxmerger.parser.SectionTreeBuilder;
import com.docxmerger.util.Messages;
import com.formdev.flatlaf.FlatDarkLaf;
import com.formdev.flatlaf.FlatLightLaf;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.slf4j.LoggerFactory;

import javax.swing.*;
import javax.swing.table.DefaultTableCellRenderer;
import javax.swing.table.TableCellRenderer;
import javax.swing.table.AbstractTableModel;
import javax.swing.tree.DefaultMutableTreeNode;
import javax.swing.tree.DefaultTreeCellRenderer;
import javax.swing.tree.TreeCellRenderer;
import javax.swing.tree.DefaultTreeModel;
import javax.swing.tree.TreePath;
import javax.swing.tree.TreeSelectionModel;
import javax.swing.event.DocumentEvent;
import javax.swing.event.DocumentListener;
import javax.swing.filechooser.FileNameExtensionFilter;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileWriter;
import java.io.OutputStreamWriter;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.Files;
import java.text.SimpleDateFormat;
import java.util.*;
import java.util.List;

/**
 * DOCX 章节合并工具 - 桌面 GUI（Swing）。
 *
 * 设计要点：
 * - 进程内复用合并引擎（SectionTreeBuilder / MergeRule / MergeExecutor），避免把源文件路径写进
 *   "--rules" 字符串而触发 MergeRule.parse 对 Windows 路径冒号（C:/...）的截断 bug。
 * - 引擎日志经自定义 logback appender 实时回显到日志区。
 * - 合并在 SwingWorker 后台线程执行，UI 不卡死；耗时与产物大小完成后汇总。
 * - 章节树支持「层级过滤」「搜索过滤」「展开/折叠全部」，便于浏览大文档（如数千章节的 2.docx）。
 * - 合并规则可保存/载入为 JSON，跨会话复用，并可记住源/目标文件路径自动重开。
 */
public class MergeGuiApp extends JFrame {

    private Path sourcePath;
    private Path effectiveSourcePath;
    private Path targetPath;
    private Path effectiveTargetPath;
    private final List<GuiRule> rules = new ArrayList<>();

    private SectionNode sourceRoot;
    private SectionNode targetRoot;
    private int sourceMaxLevel = 0; // 0 = 全部层级
    private int targetMaxLevel = 0;
    private String sourceQuery = "";
    private String targetQuery = "";
    private JMenu recentSrcMenu, recentTgtMenu;
    private final List<Path> batchTargets = new ArrayList<>();
    private final ButtonGroup themeGroup = new ButtonGroup();
    private final JRadioButtonMenuItem miThemeLight = new JRadioButtonMenuItem(Messages.get("menu.theme.light"), true);
    private final JRadioButtonMenuItem miThemeDark = new JRadioButtonMenuItem(Messages.get("menu.theme.dark"), false);
    private final JLabel targetCountLabel = new JLabel(Messages.get("target.count", 1));
    private final JButton batchBtn = makeBtn(Messages.get("btn.batchTarget"), e -> addBatchTargets());

    // 合并遮罩 / 取消
    private final java.util.concurrent.atomic.AtomicBoolean cancelRequested =
        new java.util.concurrent.atomic.AtomicBoolean(false);
    private final JButton cancelBtn = new JButton(Messages.get("btn.cancelMerge"));
    private JPanel mergeOverlay;       // 半透明遮罩（glassPane）
    private JPanel overlayBox;         // 遮罩中央卡片（需跟随主题刷新颜色）
    private JLabel overlayLabel;       // 遮罩中央提示文字
    private boolean merging = false;   // 是否处于合并进行中（用于遮罩恢复判断）
    private MergeWorker currentWorker; // 当前正在执行的合并任务（取消时用）
    // 日志 / 预检诊断面板
    private boolean showDiagPanel = false;  // 默认隐藏
    private JCheckBoxMenuItem miShowDiag;
    private JTabbedPane tabs;          // 底部「日志/预检诊断」标签页（提升为字段以便菜单切换）
    private JPanel south;              // 底部容器（提升为字段）
    private JMenuBar mb;               // 菜单栏（提升为字段以便合并时禁用）

    private final JLabel sourceInfo = new JLabel(Messages.get("status.notSelected"));
    private final JLabel targetInfo = new JLabel(Messages.get("status.notSelected"));
    private final JTree sourceTreeView = new JTree(new DefaultMutableTreeNode(Messages.get("tree.sourceRoot")));
    private final JTree targetTreeView = new JTree(new DefaultMutableTreeNode(Messages.get("tree.targetRoot")));
    private final JButton normalizeBtn = new JButton(Messages.get("btn.normalizeSource"));
    private final JLabel sourceStatus = new JLabel(" ");
    private final JButton normalizeTargetBtn = new JButton(Messages.get("btn.normalizeTarget"));
    private final JLabel targetStatus = new JLabel(" ");
    private final JCheckBox normalizeOnRun = new JCheckBox(Messages.get("check.normalizeOnRun"));
    private final JButton lintBtn = new JButton(Messages.get("btn.lintSource"));
    private final JButton lintFixBtn = new JButton(Messages.get("lint.btn.downgrade"));
    private final JCheckBox lintOnRun = new JCheckBox(Messages.get("check.lintOnRun"));
    private final List<LintFinding> sourceFindings = new ArrayList<>();
    private XWPFDocument sourceLintDoc; // 预检时打开的源文档，供「一键降级」复用（不提前关闭）
    private final JTable lintTable = new JTable();
    private final LintTableModel lintModel = new LintTableModel();
    private final JLabel lintSummary = new JLabel(Messages.get("lint.summary.none"));
    private final List<LintFinding> targetFindings = new ArrayList<>();
    private XWPFDocument targetLintDoc; // 预检时打开的目标文档，供一键降级复用
    private final JButton targetLintBtn = new JButton(Messages.get("btn.lintTarget"));
    private int lintSide = 0; // 诊断页当前显示侧：0=源文档，1=目标文档
    private final JComboBox<String> lintSideCombo = new JComboBox<>(new String[] { Messages.get("lint.side.source"), Messages.get("lint.side.target") });
    private final JProgressBar sourceLoadBar = new JProgressBar();
    private final JProgressBar targetLoadBar = new JProgressBar();
    private final JTextField outputField = new JTextField();

    private final JComboBox<String> sourceDepthCombo = new JComboBox<>(
        new String[] { Messages.get("filter.depth.all"), Messages.get("filter.depth.1"), Messages.get("filter.depth.2"),
            Messages.get("filter.depth.3"), Messages.get("filter.depth.4"), Messages.get("filter.depth.5"), Messages.get("filter.depth.6") });
    private final JComboBox<String> targetDepthCombo = new JComboBox<>(
        new String[] { Messages.get("filter.depth.all"), Messages.get("filter.depth.1"), Messages.get("filter.depth.2"),
            Messages.get("filter.depth.3"), Messages.get("filter.depth.4"), Messages.get("filter.depth.5"), Messages.get("filter.depth.6") });
    private final JTextField sourceSearch = new JTextField(10);
    private final JTextField targetSearch = new JTextField(10);

    private final RuleTableModel ruleModel = new RuleTableModel();
    private final JTable ruleTable = new JTable(ruleModel);
    private final JButton runBtn = new JButton(Messages.get("btn.run"));
    private final JButton openOutBtn = new JButton(Messages.get("btn.openOutput"));
    private final JProgressBar progress = new JProgressBar();
    private final JTextArea logArea = new JTextArea();

    public static void main(String[] args) {
        // 大文档支持：放宽 POI 的 zip 条目数与单条目文本大小上限（与命令行一致）。
        // 必须在任何 XWPFDocument 打开之前设置。
        ZipSecureFile.setMaxFileCount(5_000_000);
        ZipSecureFile.setMaxTextSize(512L * 1024 * 1024); // 单条目文本上限 512MB

        // 应用 FlatLaf 主题（IntelliJ 风格），必须在创建任何 Swing 组件前 setup。
        // 启动时读取上次持久化的偏好（默认浅色）。
        boolean dark = loadThemePref();
        try {
            if (dark) FlatDarkLaf.setup(); else FlatLightLaf.setup();
        } catch (Exception ignored) {}

        SwingUtilities.invokeLater(() -> {
            MergeGuiApp app = new MergeGuiApp();
            app.attachLogAppender();
            app.setLocationRelativeTo(null);
            app.setVisible(true);
        });
    }

    public MergeGuiApp() {
        super(Messages.get("app.title"));
        setDefaultCloseOperation(EXIT_ON_CLOSE);
        setSize(1080, 820);
        initUi();
        defaultOutput();
        // 主题由 FlatLaf 统一管理（在 main 中 setup）；构造函数无需再手动换肤。
    }

    // ===================== UI =====================

    private void initUi() {
        mb = new JMenuBar();
        JMenu fileMenu = new JMenu(Messages.get("menu.file"));
        JMenuItem miSrc = new JMenuItem(Messages.get("menu.file.chooseSource"));
        JMenuItem miTgt = new JMenuItem(Messages.get("menu.file.chooseTarget"));
        JMenuItem miExit = new JMenuItem(Messages.get("menu.file.exit"));
        miSrc.addActionListener(e -> chooseSource());
        miTgt.addActionListener(e -> chooseTarget());
        miExit.addActionListener(e -> System.exit(0));
        JMenu recentMenu = new JMenu(Messages.get("menu.recent"));
        recentSrcMenu = new JMenu(Messages.get("menu.recent.source"));
        recentTgtMenu = new JMenu(Messages.get("menu.recent.target"));
        recentMenu.add(recentSrcMenu);
        recentMenu.add(recentTgtMenu);
        fileMenu.add(miSrc); fileMenu.add(miTgt); fileMenu.addSeparator();
        fileMenu.add(recentMenu); fileMenu.addSeparator(); fileMenu.add(miExit);
        refreshRecents();
        JMenu toolMenu = new JMenu(Messages.get("menu.tools"));
        JMenuItem miOpen = new JMenuItem(Messages.get("menu.tools.openOutput"));
        miOpen.addActionListener(e -> openOutputDir());
        JMenuItem miSave = new JMenuItem(Messages.get("menu.tools.saveRules"));
        miSave.addActionListener(e -> saveRules());
        JMenuItem miLoad = new JMenuItem(Messages.get("menu.tools.loadRules"));
        miLoad.addActionListener(e -> loadRules());
        toolMenu.add(miOpen); toolMenu.addSeparator(); toolMenu.add(miSave); toolMenu.add(miLoad);
        toolMenu.addSeparator();
        miShowDiag = new JCheckBoxMenuItem(Messages.get("menu.tools.showDiag"), showDiagPanel);
        miShowDiag.setToolTipText(Messages.get("menu.tools.showDiag.tip"));
        miShowDiag.addActionListener(e -> {
            showDiagPanel = miShowDiag.isSelected();
            if (tabs != null) {
                tabs.setVisible(showDiagPanel);
                if (south != null) { south.revalidate(); south.repaint(); }
            }
        });
        toolMenu.add(miShowDiag);
        JMenu helpMenu = new JMenu(Messages.get("menu.help"));
        JMenuItem miAbout = new JMenuItem(Messages.get("menu.help.about"));
        miAbout.addActionListener(e -> JOptionPane.showMessageDialog(this,
            Messages.get("about.msg"),
            Messages.get("about.title"), JOptionPane.INFORMATION_MESSAGE));
        helpMenu.add(miAbout);
        // 主题切换菜单：运行时在 FlatLaf Light / Dark 间切换，无需手写颜色代码。
        JMenu themeMenu = new JMenu(Messages.get("menu.theme"));
        miThemeLight.addActionListener(e -> applyTheme(false));
        miThemeDark.addActionListener(e -> applyTheme(true));
        themeGroup.add(miThemeLight);
        themeGroup.add(miThemeDark);
        boolean dark = loadThemePref();
        miThemeLight.setSelected(!dark);
        miThemeDark.setSelected(dark);
        themeMenu.add(miThemeLight);
        themeMenu.add(miThemeDark);
        // 语言切换菜单：简体中文 / English（切换后重建界面，保留已打开文档与规则）
        JMenu langMenu = new JMenu(Messages.get("menu.language"));
        ButtonGroup langGroup = new ButtonGroup();
        JRadioButtonMenuItem miZh = new JRadioButtonMenuItem(Messages.get("menu.language.zh"),
            "zh".equalsIgnoreCase(Messages.getLocale().getLanguage()));
        JRadioButtonMenuItem miEn = new JRadioButtonMenuItem(Messages.get("menu.language.en"),
            "en".equalsIgnoreCase(Messages.getLocale().getLanguage()));
        langGroup.add(miZh);
        langGroup.add(miEn);
        miZh.addActionListener(e -> switchLanguage(Locale.SIMPLIFIED_CHINESE));
        miEn.addActionListener(e -> switchLanguage(Locale.ENGLISH));
        langMenu.add(miZh);
        langMenu.add(miEn);
        // 主题已统一交由 FlatLaf 管理：浅色 FlatLightLaf / 深色 FlatDarkLaf。
        mb.add(fileMenu); mb.add(toolMenu); mb.add(themeMenu); mb.add(langMenu); mb.add(helpMenu);
        setJMenuBar(mb);

        JSplitPane split = new JSplitPane(JSplitPane.HORIZONTAL_SPLIT,
            buildDocPanel(Messages.get("doc.source"), sourceInfo, sourceTreeView,
                makeBtn(Messages.get("btn.chooseSource"), e -> chooseSource()), normalizeBtn, lintBtn, null, sourceStatus, true,
                buildFilterBar(sourceDepthCombo, sourceSearch, sourceTreeView), sourceLoadBar),
            buildDocPanel(Messages.get("doc.target"), targetInfo, targetTreeView,
                makeBtn(Messages.get("btn.chooseTarget"), e -> chooseTarget()), normalizeTargetBtn, batchBtn, targetLintBtn, targetStatus, false,
                buildFilterBar(targetDepthCombo, targetSearch, targetTreeView), targetLoadBar));
        split.setDividerLocation(525);
        split.setResizeWeight(0.5);

        ruleTable.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
        new ButtonColumn(ruleTable, 3, this::removeRule);
        ruleTable.getColumnModel().getColumn(3).setMaxWidth(70);
        ruleTable.getColumnModel().getColumn(3).setMinWidth(70);
        JScrollPane ruleScroll = new JScrollPane(ruleTable);
        ruleScroll.setPreferredSize(new Dimension(0, 130));

        JPanel rulePanel = new JPanel(new BorderLayout(0, 6));
        rulePanel.add(new JLabel(Messages.get("rules.title")), BorderLayout.NORTH);
        rulePanel.add(ruleScroll, BorderLayout.CENTER);
        JPanel ruleBtns = new JPanel(new FlowLayout(FlowLayout.LEFT, 6, 0));
        ruleBtns.add(makeBtn(Messages.get("rules.add"), e -> addRuleFromSelection()));
        ruleBtns.add(makeBtn(Messages.get("rules.clear"), e -> { rules.clear(); ruleModel.fireTableDataChanged(); }));
        ruleBtns.add(makeBtn(Messages.get("rules.save"), e -> saveRules()));
        ruleBtns.add(makeBtn(Messages.get("rules.load"), e -> loadRules()));
        rulePanel.add(ruleBtns, BorderLayout.SOUTH);

        JPanel outRow = new JPanel(new BorderLayout(6, 0));
        outRow.add(new JLabel(Messages.get("output.label")), BorderLayout.WEST);
        outputField.setToolTipText(Messages.get("output.tip"));
        outRow.add(outputField, BorderLayout.CENTER);
        outRow.add(makeBtn(Messages.get("output.browse"), e -> chooseOutput()), BorderLayout.EAST);

        JPanel runRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 4));
        runRow.add(normalizeOnRun);
        runRow.add(lintOnRun);
        lintOnRun.setSelected(true);
        lintOnRun.setToolTipText(Messages.get("check.lintOnRun.tip"));
        runRow.add(targetCountLabel);
        // 主要操作按钮：绿色填充主按钮，白色文字，在 Light/Dark 主题下都醒目。
        // FlatLaf 尊重 setBackground/setForeground/contentAreaFilled，因此重新启用自定义填充。
        Color runGreen = new Color(0x4E, 0x8A, 0x1E);
        runBtn.setOpaque(true);
        runBtn.setContentAreaFilled(true);
        runBtn.setBackground(runGreen);
        runBtn.setForeground(Color.WHITE);
        runBtn.setFocusPainted(true);
        runBtn.setBorder(BorderFactory.createCompoundBorder(
            BorderFactory.createLineBorder(runGreen, 2),
            BorderFactory.createEmptyBorder(2, 12, 2, 12)));
        runBtn.setFont(runBtn.getFont().deriveFont(Font.BOLD, 13f));
        runBtn.addActionListener(e -> runMerge());
        normalizeBtn.addActionListener(e -> normalizeSource());
        normalizeTargetBtn.addActionListener(e -> normalizeTarget());
        lintBtn.addActionListener(e -> runLint(true));
        targetLintBtn.addActionListener(e -> runLint(false));
        lintFixBtn.addActionListener(e -> applyLintFix());
        lintSideCombo.addActionListener(e -> refreshLintPanel());
        lintOnRun.addActionListener(e -> log(Messages.get("log.lintAuto",
            lintOnRun.isSelected() ? Messages.get("common.on") : Messages.get("common.off"))));
        runRow.add(runBtn);
        runRow.add(openOutBtn);

        // 「打开输出目录」：只要输出路径的父目录存在就启用（不必等合并完成），点击带 Windows 资源管理器兜底
        openOutBtn.addActionListener(e -> openOutputDir());
        outputField.getDocument().addDocumentListener(new SimpleDocListener(this::updateOpenOutputEnabled));
        updateOpenOutputEnabled();

        progress.setStringPainted(true);
        progress.setString(Messages.get("progress.ready"));

        logArea.setEditable(false);
        logArea.setFont(new Font(Font.MONOSPACED, Font.PLAIN, 12));
        JScrollPane logScroll = new JScrollPane(logArea);
        logScroll.setPreferredSize(new Dimension(0, 160));

        // 底部信息区改为「日志 / 预检诊断」双标签页：合并引擎日志与源文档 lint 预检结果分区展示
        // 默认隐藏（日志/诊断面板），可在「工具 → 显示日志与诊断」中开启。
        tabs = new JTabbedPane();
        tabs.add(Messages.get("tab.log"), logScroll);
        tabs.add(Messages.get("tab.lint"), buildLintPanel());
        tabs.setPreferredSize(new Dimension(0, 190));
        tabs.setVisible(showDiagPanel);

        south = new JPanel();
        south.setLayout(new BoxLayout(south, BoxLayout.Y_AXIS));
        south.setBorder(BorderFactory.createEmptyBorder(8, 10, 10, 10));
        for (Component c : new Component[] { rulePanel, Box.createVerticalStrut(8),
            outRow, Box.createVerticalStrut(6), runRow, Box.createVerticalStrut(6),
            progress, Box.createVerticalStrut(6), tabs }) {
            south.add(c);
        }

        Container cp = getContentPane();
        cp.setLayout(new BorderLayout(8, 8));
        cp.add(split, BorderLayout.CENTER);
        cp.add(south, BorderLayout.SOUTH);

        // 合并遮罩：半透明覆盖层（默认不可见），合并期间拦截鼠标并提示，防止误操作
        buildMergeOverlay();
        setGlassPane(mergeOverlay);

        // 层级过滤 / 搜索过滤 监听
        sourceDepthCombo.setSelectedIndex(0);
        targetDepthCombo.setSelectedIndex(0);
        sourceDepthCombo.addActionListener(e -> { sourceMaxLevel = sourceDepthCombo.getSelectedIndex(); renderTrees(); });
        targetDepthCombo.addActionListener(e -> { targetMaxLevel = targetDepthCombo.getSelectedIndex(); renderTrees(); });
        sourceDepthCombo.setToolTipText(Messages.get("filter.depth.tip"));
        targetDepthCombo.setToolTipText(Messages.get("filter.depth.tip"));
        sourceSearch.getDocument().addDocumentListener(new SimpleDocListener(() -> {
            sourceQuery = sourceSearch.getText(); renderTrees();
        }));
        targetSearch.getDocument().addDocumentListener(new SimpleDocListener(() -> {
            targetQuery = targetSearch.getText(); renderTrees();
        }));
    }

    /** 构建合并遮罩（glassPane）：主题感知的中央卡片 + 半透明覆盖 + 取消按钮；默认不可见。 */
    private void buildMergeOverlay() {
        mergeOverlay = new JPanel(new java.awt.GridBagLayout()) {
            @Override
            protected void paintComponent(Graphics g) {
                super.paintComponent(g);
                // 覆盖层使用纯黑 45% 不透明度，在 Light/Dark 主题下都能压暗背景并突出卡片
                g.setColor(new Color(0, 0, 0, 115));
                g.fillRect(0, 0, getWidth(), getHeight());
            }
        };
        mergeOverlay.setOpaque(false);
        mergeOverlay.setVisible(false);
        // 拦截鼠标事件，防止穿透到下方（即便下方组件已禁用，也避免误触）
        mergeOverlay.addMouseListener(new java.awt.event.MouseAdapter() {});
        mergeOverlay.addMouseMotionListener(new java.awt.event.MouseMotionAdapter() {});

        overlayBox = new JPanel(new BorderLayout(0, 16));
        overlayBox.setBorder(BorderFactory.createCompoundBorder(
            BorderFactory.createLineBorder(UIManager.getColor("Component.borderColor"), 1),
            BorderFactory.createEmptyBorder(28, 44, 28, 44)));
        overlayBox.setOpaque(true);
        refreshOverlayTheme();

        overlayLabel = new JLabel(Messages.get("overlay.merging"), SwingConstants.CENTER);
        overlayLabel.setFont(overlayLabel.getFont().deriveFont(Font.BOLD, 15f));
        overlayBox.add(overlayLabel, BorderLayout.CENTER);

        cancelBtn.setEnabled(true);
        cancelBtn.setFont(cancelBtn.getFont().deriveFont(Font.BOLD, 13f));
        cancelBtn.setPreferredSize(new Dimension(140, 34));
        cancelBtn.addActionListener(e -> {
            if (!merging) return;
            cancelRequested.set(true);
            cancelBtn.setEnabled(false);
            overlayLabel.setText(Messages.get("overlay.cancelling"));
            if (currentWorker != null) currentWorker.cancel(true);
            log(Messages.get("log.cancelRequested"));
        });
        overlayBox.add(cancelBtn, BorderLayout.SOUTH);
        mergeOverlay.add(overlayBox, new java.awt.GridBagConstraints());
    }

    /** 遮罩卡片跟随当前主题刷新背景/前景/边框（在 applyTheme 中调用）。 */
    private void refreshOverlayTheme() {
        if (overlayBox == null) return;
        overlayBox.setBackground(UIManager.getColor("Panel.background"));
        overlayBox.setForeground(UIManager.getColor("Panel.foreground"));
        overlayBox.setBorder(BorderFactory.createCompoundBorder(
            BorderFactory.createLineBorder(UIManager.getColor("Component.borderColor"), 1),
            BorderFactory.createEmptyBorder(28, 44, 28, 44)));
        if (overlayLabel != null) {
            overlayLabel.setForeground(UIManager.getColor("Label.foreground"));
        }
    }

    /** 合并开始：显示遮罩、禁用菜单与主要按钮（防止误操作）。 */
    private void startMergeUI() {
        merging = true;
        cancelRequested.set(false);
        overlayLabel.setText(Messages.get("overlay.merging"));
        cancelBtn.setEnabled(true);
        mergeOverlay.setVisible(true);
        for (int i = 0; i < mb.getMenuCount(); i++) mb.getMenu(i).setEnabled(false);
        runBtn.setEnabled(false);
        openOutBtn.setEnabled(false);
    }

    /** 合并结束：隐藏遮罩、恢复菜单与按钮。 */
    private void endMergeUI() {
        merging = false;
        mergeOverlay.setVisible(false);
        for (int i = 0; i < mb.getMenuCount(); i++) mb.getMenu(i).setEnabled(true);
        runBtn.setEnabled(true);
        updateOpenOutputEnabled();
    }

    private JPanel buildDocPanel(String title, JLabel info, JTree tree, JButton topBtn,
                                 JButton extraBtn, JButton extraBtn2, JButton extraBtn3,
                                 JLabel status, boolean isSource, JComponent filterBar,
                                 JProgressBar loadBar) {
        JPanel p = new JPanel(new BorderLayout(0, 6));
        p.setBorder(BorderFactory.createTitledBorder(title));
        JPanel head = new JPanel(new FlowLayout(FlowLayout.LEFT, 6, 2));
        head.add(topBtn);
        if (extraBtn != null) { extraBtn.setEnabled(false); head.add(extraBtn); }
        if (extraBtn2 != null) head.add(extraBtn2);
        if (extraBtn3 != null) head.add(extraBtn3);

        JPanel north = new JPanel(new BorderLayout(0, 4));
        north.add(head, BorderLayout.NORTH);
        north.add(filterBar, BorderLayout.SOUTH);
        p.add(north, BorderLayout.NORTH);

        tree.setShowsRootHandles(true);
        tree.getSelectionModel().setSelectionMode(isSource
            ? TreeSelectionModel.DISCONTIGUOUS_TREE_SELECTION
            : TreeSelectionModel.SINGLE_TREE_SELECTION);
        tree.setCellRenderer(new DefaultTreeCellRenderer() {
            @Override
            public Component getTreeCellRendererComponent(JTree t, Object v, boolean sel,
                                                          boolean exp, boolean leaf, int row, boolean focus) {
                super.getTreeCellRendererComponent(t, v, sel, exp, leaf, row, focus);
                Object uo = ((DefaultMutableTreeNode) v).getUserObject();
                if (uo instanceof SectionNode) {
                    setText(formatNodeText((SectionNode) uo));
                } else {
                    setText(uo == null ? "" : uo.toString());
                }
                return this;
            }
        });
        JScrollPane sp = new JScrollPane(tree);
        sp.setPreferredSize(new Dimension(0, 240));
        p.add(sp, BorderLayout.CENTER);

        JPanel foot = new JPanel(new BorderLayout(4, 0));
        foot.add(info, BorderLayout.NORTH);
        if (loadBar != null) {
            loadBar.setVisible(false);
            loadBar.setStringPainted(true);
            foot.add(loadBar, BorderLayout.CENTER);
        }
        if (status != null) foot.add(status, BorderLayout.SOUTH);
        p.add(foot, BorderLayout.SOUTH);
        return p;
    }

    private JPanel buildFilterBar(JComboBox<String> depth, JTextField search, JTree tree) {
        JPanel bar = new JPanel(new FlowLayout(FlowLayout.LEFT, 4, 2));
        bar.add(new JLabel(Messages.get("filter.level")));
        bar.add(depth);
        bar.add(new JLabel(Messages.get("filter.search")));
        bar.add(search);
        bar.add(makeBtn(Messages.get("filter.expand"), e -> expandAll(tree)));
        bar.add(makeBtn(Messages.get("filter.collapse"), e -> collapseAll(tree)));
        return bar;
    }

    private JButton makeBtn(String label, java.awt.event.ActionListener a) {
        JButton b = new JButton(label);
        b.addActionListener(a);
        return b;
    }

    // ===================== 文件选择 =====================

    private void chooseSource() {
        File f = pickDocx();
        if (f != null) openSource(f);
    }

    private void chooseTarget() {
        File f = pickDocx();
        if (f != null) openTarget(f);
    }

    private void openSource(File f) {
        sourcePath = f.toPath();
        effectiveSourcePath = sourcePath;
        normalizeOnRun.setSelected(false);
        closeLintDoc();
        sourceFindings.clear();
        // 重新选择源文档后清空旧合并规则，避免沿用上一文档的规则导致错误合并
        rules.clear();
        ruleModel.fireTableDataChanged();
        if (lintSide == 0) {
            lintModel.fireTableDataChanged();
            lintSummary.setForeground(Color.GRAY);
            lintSummary.setText(Messages.get("lint.summary.none"));
            lintFixBtn.setEnabled(false);
        }
        lintBtn.setEnabled(true);
        sourceStatus.setText(" ");
        log(Messages.get("log.sourceSelected", f.getName()));
        loadTree(f.toPath(), true);
        RecentsStore.addSource(f.getAbsolutePath());
        refreshRecents();
    }

    private void openTarget(File f) {
        targetPath = f.toPath();
        effectiveTargetPath = targetPath;
        targetStatus.setText(" ");
        closeTargetLintDoc();
        targetFindings.clear();
        // 重新选择目标文档后清空旧合并规则，避免沿用上一文档的规则导致错误合并
        rules.clear();
        ruleModel.fireTableDataChanged();
        if (lintSide == 1) {
            lintModel.fireTableDataChanged();
            lintSummary.setForeground(Color.GRAY);
            lintSummary.setText(Messages.get("lint.summary.none.target"));
            lintFixBtn.setEnabled(false);
        }
        targetLintBtn.setEnabled(true);
        log(Messages.get("log.targetSelected", f.getName()));
        loadTree(f.toPath(), false);
        RecentsStore.addTarget(f.getAbsolutePath());
        refreshRecents();
        updateTargetCount();
    }

    /** 重建「最近文件」菜单 */
    private void refreshRecents() {
        buildRecentMenu(recentSrcMenu, RecentsStore.getSources(), true);
        buildRecentMenu(recentTgtMenu, RecentsStore.getTargets(), false);
    }

    private void buildRecentMenu(JMenu menu, List<RecentsStore.Entry> entries, boolean isSource) {
        if (menu == null) return;
        menu.removeAll();
        if (entries.isEmpty()) {
            JMenuItem empty = new JMenuItem(Messages.get("recents.empty"));
            empty.setEnabled(false);
            menu.add(empty);
            return;
        }
        for (RecentsStore.Entry e : entries) {
            File f = new File(e.path);
            JMenuItem mi = new JMenuItem(shorten(e.path));
            mi.setToolTipText(e.path);
            mi.setEnabled(f.exists());
            mi.addActionListener(ev -> {
                if (isSource) openSource(f); else openTarget(f);
            });
            menu.add(mi);
        }
    }

    private static String shorten(String p) {
        if (p == null) return "";
        int idx = p.lastIndexOf(File.separatorChar);
        String name = idx >= 0 ? p.substring(idx + 1) : p;
        int dir = p.lastIndexOf(File.separatorChar, idx - 1);
        String prefix = dir >= 0 ? p.substring(0, dir + 1) : "";
        return prefix + "…" + File.separatorChar + name;
    }

    private void addBatchTargets() {
        JFileChooser fc = new JFileChooser();
        fc.setMultiSelectionEnabled(true);
        fc.setFileFilter(new FileNameExtensionFilter(Messages.get("dlg.filter.docx"), "docx"));
        if (fc.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
            for (File f : fc.getSelectedFiles()) {
                Path p = f.toPath();
                if (!batchTargets.contains(p) && !p.equals(targetPath)) {
                    batchTargets.add(p);
                    RecentsStore.addTarget(f.getAbsolutePath());
                }
            }
            updateTargetCount();
            refreshRecents();
            log(Messages.get("log.batchAdded", batchTargets.size()));
        }
    }

    private void updateTargetCount() {
        int n = (targetPath != null ? 1 : 0) + batchTargets.size();
        targetCountLabel.setText(n > 1 ? Messages.get("target.count.batch", n)
                                       : Messages.get("target.count", n));
    }

    private static String stem(Path p) {
        String n = p.getFileName().toString();
        return n.replaceAll("(?i)\\.docx$", "");
    }

    private void chooseOutput() {
        JFileChooser fc = new JFileChooser();
        fc.setDialogTitle(Messages.get("dlg.output.title"));
        fc.setFileFilter(new FileNameExtensionFilter(Messages.get("dlg.filter.docx"), "docx"));
        fc.setSelectedFile(new File(outputField.getText()));
        if (fc.showSaveDialog(this) == JFileChooser.APPROVE_OPTION) {
            String p = fc.getSelectedFile().getAbsolutePath();
            if (!p.toLowerCase().endsWith(".docx")) p += ".docx";
            outputField.setText(p);
        }
    }

    private File pickDocx() {
        JFileChooser fc = new JFileChooser();
        fc.setFileFilter(new FileNameExtensionFilter(Messages.get("dlg.filter.docx"), "docx"));
        return fc.showOpenDialog(this) == JFileChooser.APPROVE_OPTION ? fc.getSelectedFile() : null;
    }

    private void defaultOutput() {
        String home = System.getProperty("user.home");
        outputField.setText(home + File.separator + "Desktop" + File.separator
            + "merge-output" + File.separator + "merged.docx");
    }

    // ===================== 加载章节树 =====================

    private void loadTree(Path file, boolean isSource) {
        (isSource ? sourceInfo : targetInfo).setText(Messages.get("load.analyzing"));
        JProgressBar bar = isSource ? sourceLoadBar : targetLoadBar;
        bar.setIndeterminate(true);
        bar.setString(Messages.get("load.bar", sideName(isSource)));
        bar.setVisible(true);
        new LoadWorker(file, isSource).execute();
    }

    private class LoadWorker extends SwingWorker<SectionNode, Integer> {
        private final Path file;
        private final boolean isSource;
        LoadWorker(Path file, boolean isSource) { this.file = file; this.isSource = isSource; }
        @Override
        protected SectionNode doInBackground() throws Exception {
            publish(0);
            try (XWPFDocument doc = new XWPFDocument(new FileInputStream(file.toFile()))) {
                publish(20);
                return SectionTreeBuilder.build(doc, (cur, total) -> {
                    if (total > 0) {
                        int pct = 20 + (int) (75.0 * cur / total + 0.5);
                        publish(Math.min(pct, 95));
                    }
                });
            }
        }
        @Override
        protected void process(List<Integer> chunks) {
            int pct = chunks.get(chunks.size() - 1);
            JProgressBar bar = isSource ? sourceLoadBar : targetLoadBar;
            bar.setIndeterminate(false);
            bar.setValue(pct);
            bar.setString(Messages.get("load.progress", sideName(isSource), pct));
        }
        @Override
        protected void done() {
            try {
                SectionNode root = get();
                if (isSource) sourceRoot = root; else targetRoot = root;
                renderTrees();

                int count = countHeadings(root);
                JLabel info = isSource ? sourceInfo : targetInfo;
                info.setText(Messages.get("doc.info.fmt", file.getFileName(),
                    humanSize(file.toFile().length()), count));
                JLabel status = isSource ? sourceStatus : targetStatus;
                JButton normBtn = isSource ? normalizeBtn : normalizeTargetBtn;
                if (count == 0) {
                    status.setForeground(Color.RED);
                    status.setText(Messages.get("status.noHeading", sideName(isSource)));
                    normBtn.setEnabled(true);
                } else {
                    status.setForeground(Color.GRAY);
                    status.setText(" ");
                    normBtn.setEnabled(false);
                }
                log(isSource ? Messages.get("log.sourceAnalyzed", count)
                                 : Messages.get("log.targetAnalyzed", count));
            } catch (Exception e) {
                (isSource ? sourceInfo : targetInfo).setText(Messages.get("load.failed"));
                log(Messages.get("load.analyzeFailed", e.getMessage()));
            }
            JProgressBar bar = isSource ? sourceLoadBar : targetLoadBar;
            bar.setIndeterminate(false);
            bar.setValue(100);
            bar.setString(Messages.get("load.done"));
            bar.setVisible(false);
        }
    }

    /** 按当前层级/搜索过滤重新渲染两棵树 */
    private void renderTrees() {
        if (sourceRoot != null) {
            setTreeModel(sourceTreeView, sourceRoot, sourceMaxLevel, sourceQuery, Messages.get("tree.sourceRoot"));
        }
        if (targetRoot != null) {
            setTreeModel(targetTreeView, targetRoot, targetMaxLevel, targetQuery, Messages.get("tree.targetRoot"));
        }
    }

    private void setTreeModel(JTree view, SectionNode root, int maxLevel, String query, String rootLabel) {
        DefaultMutableTreeNode vr = new DefaultMutableTreeNode(rootLabel);
        String q = query == null ? "" : query.trim().toLowerCase();
        for (SectionNode c : root.getChildren()) {
            DefaultMutableTreeNode tn = buildNode(c, maxLevel, q);
            if (tn != null) vr.add(tn);
        }
        view.setModel(new DefaultTreeModel(vr));
        // 搜索时展开匹配分支，便于定位；普通层级过滤也全部展开
        for (int i = 0; i < view.getRowCount(); i++) view.expandRow(i);
    }

    /** 递归构建过滤后的树节点；depthOk 且（自身匹配或子孙有匹配）才保留 */
    private DefaultMutableTreeNode buildNode(SectionNode node, int maxLevel, String q) {
        boolean depthOk = maxLevel <= 0 || node.getHeadingLevel() <= maxLevel;
        if (!depthOk) return null;
        boolean selfMatch = q.isEmpty() || formatNodeText(node).toLowerCase().contains(q);
        DefaultMutableTreeNode tn = null;
        for (SectionNode c : node.getChildren()) {
            DefaultMutableTreeNode ct = buildNode(c, maxLevel, q);
            if (ct != null) {
                if (tn == null) tn = new DefaultMutableTreeNode(node);
                tn.add(ct);
            }
        }
        if (tn != null) return tn;
        if (selfMatch) return new DefaultMutableTreeNode(node);
        return null;
    }

    private void expandAll(JTree t) {
        for (int i = 0; i < t.getRowCount(); i++) t.expandRow(i);
    }

    private void collapseAll(JTree t) {
        for (int i = t.getRowCount() - 1; i >= 0; i--) t.collapseRow(i);
    }

    private int countHeadings(SectionNode root) {
        int n = 0;
        Deque<SectionNode> s = new ArrayDeque<>(root.getChildren());
        while (!s.isEmpty()) {
            SectionNode x = s.pop();
            if (x.getHeadingLevel() > 0) n++;
            s.addAll(x.getChildren());
        }
        return n;
    }

    // ===================== 规范化 =====================

    private static String formatNodeText(SectionNode n) {
        if (n.getHeadingLevel() <= 0) return Messages.get("format.preamble");
        String sn = n.getSectionNumber();
        String text = n.getHeadingText();
        if (text == null || text.trim().isEmpty()) return sn == null ? "" : sn;
        String t = text.trim();
        if (sn != null && !sn.isEmpty()) {
            // 如果标题文本已经以章节号开头，就不再重复拼接
            if (t.startsWith(sn + " ") || t.startsWith(sn + ".") || t.startsWith(sn + "、") || t.equals(sn)) {
                return t;
            }
        }
        return (sn == null || sn.isEmpty() ? "" : sn + " ") + t;
    }

    private void normalizeSource() {
        if (sourcePath == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.selectSourceFirst")); return; }
        normalizeBtn.setEnabled(false);
        sourceStatus.setForeground(Color.GRAY);
        sourceStatus.setText(Messages.get("norm.running"));
        new SwingWorker<Path, Void>() {
            @Override protected Path doInBackground() throws Exception {
                Path tmp = Paths.get(System.getProperty("java.io.tmpdir"), "docx_merger_gui_norm",
                    sourcePath.getFileName().toString().replaceAll("\\.docx$", "_norm.docx"));
                tmp.toFile().getParentFile().mkdirs();
                DocxNormalizer.normalize(sourcePath.toString(), tmp.toString());
                return tmp;
            }
            @Override protected void done() {
                try {
                    Path tmp = get();
                    effectiveSourcePath = tmp;
                    normalizeOnRun.setSelected(true);
                    sourceStatus.setForeground(new Color(0x3B, 0x6D, 0x11));
                    sourceStatus.setText(Messages.get("norm.done"));
                    log(Messages.get("log.sourceNormalized", tmp.getFileName()));
                    closeLintDoc();
                    sourceFindings.clear();
                    lintModel.fireTableDataChanged();
                    lintSummary.setForeground(Color.GRAY);
                    lintSummary.setText(Messages.get("lint.summary.normalized"));
                    lintFixBtn.setEnabled(false);
                    loadTree(tmp, true);
                } catch (Exception e) {
                    sourceStatus.setForeground(Color.RED);
                    sourceStatus.setText(Messages.get("norm.failed"));
                    log(Messages.get("norm.failed.log", e.getMessage()));
                    normalizeBtn.setEnabled(true);
                }
            }
        }.execute();
    }

    private void normalizeTarget() {
        if (targetPath == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.selectTargetFirst")); return; }
        normalizeTargetBtn.setEnabled(false);
        targetStatus.setForeground(Color.GRAY);
        targetStatus.setText(Messages.get("norm.running"));
        new SwingWorker<Path, Void>() {
            @Override protected Path doInBackground() throws Exception {
                Path tmp = Paths.get(System.getProperty("java.io.tmpdir"), "docx_merger_gui_norm",
                    targetPath.getFileName().toString().replaceAll("\\.docx$", "_norm.docx"));
                tmp.toFile().getParentFile().mkdirs();
                DocxNormalizer.normalize(targetPath.toString(), tmp.toString());
                return tmp;
            }
            @Override protected void done() {
                try {
                    Path tmp = get();
                    effectiveTargetPath = tmp;
                    targetStatus.setForeground(new Color(0x3B, 0x6D, 0x11));
                    targetStatus.setText(Messages.get("norm.done"));
                    log(Messages.get("log.targetNormalized", tmp.getFileName()));
                    loadTree(tmp, false);
                } catch (Exception e) {
                    targetStatus.setForeground(Color.RED);
                    targetStatus.setText(Messages.get("norm.failed"));
                    log(Messages.get("norm.failed.log", e.getMessage()));
                    normalizeTargetBtn.setEnabled(true);
                }
            }
        }.execute();
    }

    // ===================== 规则 =====================

    private void addRuleFromSelection() {
        if (sourceRoot == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.selectAnalyzedSource")); return; }
        if (targetPath == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.selectTargetFirst")); return; }

        TreePath[] srcPaths = sourceTreeView.getSelectionPaths();
        if (srcPaths == null || srcPaths.length == 0) {
            JOptionPane.showMessageDialog(this, Messages.get("msg.selectAtLeastOne")); return;
        }
        TreePath tgtPath = targetTreeView.getSelectionPath();
        if (tgtPath == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.selectAnchor")); return; }

        List<SectionNode> srcNodes = new ArrayList<>();
        for (TreePath tp : srcPaths) {
            Object uo = ((DefaultMutableTreeNode) tp.getLastPathComponent()).getUserObject();
            if (uo instanceof SectionNode && ((SectionNode) uo).getHeadingLevel() > 0) srcNodes.add((SectionNode) uo);
        }
        if (srcNodes.isEmpty()) { JOptionPane.showMessageDialog(this, Messages.get("msg.invalidSourceSel")); return; }
        Object tuo = ((DefaultMutableTreeNode) tgtPath.getLastPathComponent()).getUserObject();
        if (!(tuo instanceof SectionNode) || ((SectionNode) tuo).getHeadingLevel() == 0) {
            JOptionPane.showMessageDialog(this, Messages.get("msg.invalidTargetAnchor")); return;
        }
        SectionNode tgt = (SectionNode) tuo;

        MergeRule.InsertMode mode = promptMode();
        if (mode == null) return;

        srcNodes.sort(Comparator.comparing(SectionNode::getSectionNumber, SECTION_CMP));
        List<String> nums = new ArrayList<>();
        String range = tryRangeNotation(srcNodes);
        if (range != null) nums.add(range);
        else for (SectionNode n : srcNodes) nums.add(n.getSectionNumber());

        for (String num : reverseCopy(nums)) {
            rules.add(new GuiRule(num, lookupTitle(num, srcNodes),
                tgt.getSectionNumber(), tgt.getHeadingText(), mode));
        }
        coalesceRules();
        ruleModel.fireTableDataChanged();
        log(Messages.get("log.ruleAdded", String.join("/", nums), tgt.getSectionNumber(),
            mode == MergeRule.InsertMode.SIBLING ? Messages.get("rules.mode.sibling")
                                                 : Messages.get("rules.mode.child")));
    }

    private MergeRule.InsertMode promptMode() {
        Object[] opts = { Messages.get("dlg.mode.sibling"), Messages.get("dlg.mode.child") };
        int c = JOptionPane.showOptionDialog(this, Messages.get("dlg.mode.msg"), Messages.get("dlg.mode.title"),
            JOptionPane.DEFAULT_OPTION, JOptionPane.QUESTION_MESSAGE, null, opts, opts[0]);
        if (c == 0) return MergeRule.InsertMode.SIBLING;
        if (c == 1) return MergeRule.InsertMode.CHILD;
        return null;
    }

    private String lookupTitle(String num, List<SectionNode> srcNodes) {
        if (num.contains("-")) {
            // 区间规则的标题显示为“（区间 1–10）”，避免表格列出现“编号 编号”的重复。
            int dash = num.indexOf('-');
            String a = num.substring(0, dash), b = num.substring(dash + 1);
            String pre = a.contains(".") ? a.substring(0, a.lastIndexOf('.') + 1) : "";
            try {
                int av = Integer.parseInt(a.substring(pre.length()));
                int bv = Integer.parseInt(b.substring(pre.length()));
                return Messages.get("rule.range", av, bv);
            } catch (NumberFormatException e) {
                return Messages.get("rule.range.short");
            }
        }
        for (SectionNode n : srcNodes) if (n.getSectionNumber().equals(num)) return n.getHeadingText();
        SectionNode found = sourceRoot.findByNumber(num);
        return found != null ? found.getHeadingText() : num;
    }

    private String tryRangeNotation(List<SectionNode> nodes) {
        if (nodes.size() < 2) return null;
        SectionNode parent = nodes.get(0).getParent();
        List<Integer> lasts = new ArrayList<>();
        String prefix = null;
        for (SectionNode n : nodes) {
            if (n.getParent() != parent) return null;
            String num = n.getSectionNumber();
            int dot = num.lastIndexOf('.');
            String pre = dot < 0 ? "" : num.substring(0, dot + 1);
            String last = dot < 0 ? num : num.substring(dot + 1);
            if (!last.matches("\\d+")) return null;
            if (prefix == null) prefix = pre; else if (!prefix.equals(pre)) return null;
            lasts.add(Integer.parseInt(last));
        }
        for (int i = 1; i < lasts.size(); i++) if (lasts.get(i) != lasts.get(i - 1) + 1) return null;
        return prefix + lasts.get(0) + "-" + prefix + lasts.get(lasts.size() - 1);
    }

    /** 章节编号比较器：支持普通编号与区间串（取区间起点作为排序键）。 */
    static final Comparator<String> SECTION_CMP = (a, b) -> {
        int[] sa = sectionKey(a), sb = sectionKey(b);
        int len = Math.max(sa.length, sb.length);
        for (int i = 0; i < len; i++) {
            int x = i < sa.length ? sa[i] : 0;
            int y = i < sb.length ? sb[i] : 0;
            if (x != y) return Integer.compare(x, y);
        }
        return 0;
    };

    /** 把编号（或区间串）解析为整数段，区间串只取“-”之前的起始编号。 */
    static int[] sectionKey(String num) {
        String start = num.contains("-") ? num.substring(0, num.indexOf('-')) : num;
        String[] parts = start.split("\\.");
        int[] key = new int[parts.length];
        for (int i = 0; i < parts.length; i++) key[i] = Integer.parseInt(parts[i]);
        return key;
    }

    private static <T> List<T> reverseCopy(List<T> in) {
        List<T> out = new ArrayList<>(in);
        Collections.reverse(out);
        return out;
    }

    private void removeRule(int row) {
        if (row >= 0 && row < rules.size()) {
            rules.remove(row);
            ruleModel.fireTableDataChanged();
        }
    }

    /** 把同源同锚、末段编号连续的相邻规则合并/扩展为一条区间规则，减少表格噪音（无论一次性多选还是分批添加）。 */
    private void coalesceRules() {
        if (rules.size() < 2) return;
        rules.sort(Comparator.comparing((GuiRule r) -> r.targetNumber)
            .thenComparingInt(r -> r.mode.ordinal())
            .thenComparing(r -> r.sourceNumber, SECTION_CMP));
        List<GuiRule> out = new ArrayList<>();
        for (GuiRule r : rules) {
            if (!out.isEmpty()) {
                GuiRule last = out.get(out.size() - 1);
                if (last.targetNumber.equals(r.targetNumber) && last.mode == r.mode
                        && canExtendRange(last.sourceNumber, r.sourceNumber)) {
                    out.set(out.size() - 1, extendToRangeRule(last, r));
                    continue;
                }
            }
            out.add(r);
        }
        rules.clear();
        rules.addAll(out);
    }

    /** 解析编号（单号或区间串 prefix+a-prefix+b）的前缀与 [start, end] 末段。 */
    private static int[] rangeEnds(String num, String[] prefixOut) {
        int dash = num.indexOf('-');
        if (dash < 0) {
            String pre = num.contains(".") ? num.substring(0, num.lastIndexOf('.') + 1) : "";
            int v = Integer.parseInt(num.substring(pre.length()));
            prefixOut[0] = pre;
            return new int[]{v, v};
        }
        String a = num.substring(0, dash), b = num.substring(dash + 1);
        String pre = a.contains(".") ? a.substring(0, a.lastIndexOf('.') + 1) : "";
        int av = Integer.parseInt(a.substring(pre.length()));
        int bv = Integer.parseInt(b.substring(pre.length()));
        prefixOut[0] = pre;
        return new int[]{av, bv};
    }

    private static boolean canExtendRange(String lastNum, String rNum) {
        String[] p1 = new String[1], p2 = new String[1];
        int[] e1 = rangeEnds(lastNum, p1);
        int[] e2 = rangeEnds(rNum, p2);
        return p1[0].equals(p2[0]) && e2[0] == e1[1] + 1;
    }

    /** 把两个连续编号/区间串合并为一个新区间串（last 在前，r 紧跟其后）。 */
    static String extendRange(String lastNum, String rNum) {
        String[] p1 = new String[1];
        int[] e1 = rangeEnds(lastNum, p1);
        String[] p2 = new String[1];
        int[] e2 = rangeEnds(rNum, p2);
        return p1[0] + e1[0] + "-" + p1[0] + e2[1];
    }

    private static GuiRule extendToRangeRule(GuiRule last, GuiRule r) {
        String range = extendRange(last.sourceNumber, r.sourceNumber);
        String[] p1 = new String[1];
        int[] e1 = rangeEnds(last.sourceNumber, p1);
        String[] p2 = new String[1];
        int[] e2 = rangeEnds(r.sourceNumber, p2);
        String title = Messages.get("rule.range", e1[0], e2[1]);
        return new GuiRule(range, title, last.targetNumber, last.targetTitle, last.mode);
    }

    // ===================== 规则保存 / 载入 =====================

    private void saveRules() {
        if (rules.isEmpty()) { JOptionPane.showMessageDialog(this, Messages.get("msg.noRuleToSave")); return; }
        JFileChooser fc = new JFileChooser();
        fc.setDialogTitle(Messages.get("dlg.saveRules.title"));
        fc.setFileFilter(new FileNameExtensionFilter(Messages.get("dlg.filter.rules"), "json"));
        fc.setSelectedFile(new File("merge-rules.json"));
        if (fc.showSaveDialog(this) == JFileChooser.APPROVE_OPTION) {
            try {
                List<RuleConfigIO.RuleEntry> entries = new ArrayList<>();
                for (GuiRule r : rules) {
                    entries.add(new RuleConfigIO.RuleEntry(
                        r.sourceNumber, r.sourceTitle, r.targetNumber, r.targetTitle, r.mode.name()));
                }
                String json = RuleConfigIO.toJson(entries,
                    sourcePath == null ? "" : sourcePath.toString(),
                    targetPath == null ? "" : targetPath.toString());
                try (OutputStreamWriter w = new OutputStreamWriter(
                        new java.io.FileOutputStream(fc.getSelectedFile()), StandardCharsets.UTF_8)) {
                    w.write(json);
                }
                log(Messages.get("log.rulesSaved", fc.getSelectedFile().getName(), entries.size()));
            } catch (Exception e) {
                log(Messages.get("log.saveFailed", e.getMessage()));
            }
        }
    }

    private void loadRules() {
        JFileChooser fc = new JFileChooser();
        fc.setDialogTitle(Messages.get("dlg.loadRules.title"));
        fc.setFileFilter(new FileNameExtensionFilter(Messages.get("dlg.filter.rules"), "json"));
        if (fc.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
            try {
                RuleConfigIO.RuleConfig cfg = RuleConfigIO.fromJson(fc.getSelectedFile());
                // 若配置中记录了源/目标文件且存在，则自动重开
                boolean reopened = false;
                if (cfg.sourceFile != null) {
                    File sf = new File(cfg.sourceFile);
                    if (sf.exists()) { sourcePath = sf.toPath(); effectiveSourcePath = sf.toPath(); loadTree(sf.toPath(), true); reopened = true; }
                }
                if (cfg.targetFile != null) {
                    File tf = new File(cfg.targetFile);
                    if (tf.exists()) { targetPath = tf.toPath(); effectiveTargetPath = tf.toPath(); loadTree(tf.toPath(), false); reopened = true; }
                }
                rules.clear();
                for (RuleConfigIO.RuleEntry e : cfg.rules) {
                    MergeRule.InsertMode mode = "CHILD".equalsIgnoreCase(e.mode)
                        ? MergeRule.InsertMode.CHILD : MergeRule.InsertMode.SIBLING;
                    rules.add(new GuiRule(e.sourceNumber, e.sourceTitle, e.targetNumber, e.targetTitle, mode));
                }
                coalesceRules();
                ruleModel.fireTableDataChanged();
                String msg = reopened
                    ? Messages.get("log.rulesLoadedReopened", rules.size())
                    : Messages.get("log.rulesLoaded", rules.size());
                log(msg);
            } catch (Exception e) {
                log(Messages.get("log.loadFailed", e.getMessage()));
            }
        }
    }

    // ===================== 执行合并 =====================

    private void runMerge() {
        if (effectiveSourcePath == null) {
            JOptionPane.showMessageDialog(this, Messages.get("msg.selectSourceFirst")); return;
        }
        List<Path> allTargets = new ArrayList<>();
        if (effectiveTargetPath != null) allTargets.add(effectiveTargetPath);
        allTargets.addAll(batchTargets);
        if (allTargets.isEmpty()) {
            JOptionPane.showMessageDialog(this, Messages.get("msg.needTarget")); return;
        }
        if (rules.isEmpty()) { JOptionPane.showMessageDialog(this, Messages.get("msg.needRule")); return; }
        String out = outputField.getText().trim();
        if (out.isEmpty()) { JOptionPane.showMessageDialog(this, Messages.get("msg.needOutput")); return; }

        // 规则按 (目标锚点+模式) 分组，组间反向保持顺序
        Map<String, List<GuiRule>> groups = new LinkedHashMap<>();
        for (GuiRule r : rules) {
            groups.computeIfAbsent(r.targetNumber + "|" + r.mode, k -> new ArrayList<>()).add(r);
        }

        File outFile0 = new File(out);
        File outDir = outFile0.getParentFile();
        if (outDir == null) outDir = new File(".");
        String baseName = outFile0.getName().replaceAll("(?i)\\.docx$", "");

        List<MergePlan> plans = new ArrayList<>();
        boolean singleTarget = allTargets.size() == 1;
        for (int ti = 0; ti < allTargets.size(); ti++) {
            Path tgt = allTargets.get(ti);
            String outName = singleTarget ? baseName + ".docx" : baseName + "_" + stem(tgt) + ".docx";
            Path outPath = outDir.toPath().resolve(outName);
            outPath.toFile().getParentFile().mkdirs();
            MergePlan plan = new MergePlan();
            plan.setTargetFile(tgt);
            plan.setOutputFile(outPath);
            plan.setNormalizeSources(normalizeOnRun.isSelected());
            plan.setLintBeforeMerge(lintOnRun.isSelected());
            for (List<GuiRule> g : groups.values()) {
                for (GuiRule r : reverseCopy(g)) {
                    // 界面上可能把连续章节压缩成区间串（如 3.2.1.2.2.29-3.2.1.2.2.33）；
                    // 运行时必须展开为多条独立规则，否则 executor 会把区间串当作字面章节号定位失败/丢章。
                    for (String num : reverseCopy(MergeRule.expandSectionRange(r.sourceNumber))) {
                        plan.addRule(new MergeRule(effectiveSourcePath, num, r.targetNumber, r.mode));
                    }
                }
            }
            plans.add(plan);
        }

        startMergeUI();
        progress.setIndeterminate(true);
        progress.setString(Messages.get("merge.running"));
        log(Messages.get("log.mergeStart", plans.size()));
        for (MergePlan p : plans) {
            log("→ " + p.getTargetFile().getFileName() + "  <-  " + effectiveSourcePath.getFileName());
        }

        currentWorker = new MergeWorker(plans);
        currentWorker.execute();
    }

    private class MergeWorker extends SwingWorker<String, Void> {
        private final List<MergePlan> plans;
        private final long t0 = System.currentTimeMillis();
        MergeWorker(List<MergePlan> plans) { this.plans = plans; }
        @Override protected String doInBackground() throws Exception {
            int n = plans.size();
            for (int ti = 0; ti < n; ti++) {
                if (isCancelled() || cancelRequested.get()) break;
                final int tiF = ti;
                MergeExecutor.execute(plans.get(ti), (done, total, msg) -> {
                    int base = (int) (tiF * 100.0 / n);
                    int next = (int) ((tiF + 1) * 100.0 / n);
                    int pct = total > 0 ? base + (int) ((next - base) * done / (double) total + 0.5) : base;
                    final int fp = pct;
                    SwingUtilities.invokeLater(() -> {
                        progress.setIndeterminate(false);
                        progress.setValue(fp);
                        progress.setString(Messages.get("merge.progress", tiF + 1, n, msg, fp));
                    });
                }, cancelRequested);
            }
            return null;
        }
        @Override protected void done() {
            long ms = System.currentTimeMillis() - t0;
            progress.setIndeterminate(false);
            boolean cancelled = isCancelled() || cancelRequested.get();
            try {
                get();
            } catch (java.util.concurrent.CancellationException | InterruptedException e) {
                cancelled = true;
            } catch (java.util.concurrent.ExecutionException e) {
                Throwable cause = e.getCause() != null ? e.getCause() : e;
                if (!cancelled) {
                    progress.setString(Messages.get("merge.failed"));
                    log(Messages.get("merge.failed.log", cause.getMessage()));
                }
            } catch (Exception e) {
                if (!cancelled) {
                    progress.setString(Messages.get("merge.failed"));
                    log(Messages.get("merge.failed.log", e.getMessage()));
                }
            }
            if (cancelled) {
                // 取消后检查是否已有产物写出（取消检查点与写文件之间存在极小竞态）
                boolean anyOutput = false;
                for (MergePlan p : plans) {
                    if (p.getOutputFile().toFile().exists()) { anyOutput = true; break; }
                }
                progress.setString(anyOutput ? Messages.get("merge.cancelled.partial")
                                                  : Messages.get("merge.cancelled.none"));
                log(Messages.get("log.mergeCancelled"));
            } else {
                double mb = 0;
                for (MergePlan p : plans) {
                    Path o = p.getOutputFile();
                    if (o.toFile().exists()) mb += o.toFile().length() / (1024.0 * 1024.0);
                }
                String msg = Messages.get("merge.success", plans.size(),
                    String.format("%.1f", ms / 1000.0), String.format("%.1f", mb));
                progress.setString(msg);
                log(Messages.get("log.mergeSuccess", msg));
                for (MergePlan p : plans) log(Messages.get("log.mergeOutput", p.getOutputFile()));
            }
            currentWorker = null;
            endMergeUI();
        }
    }

    // ===================== 主题（由 FlatLaf 统一管理） =====================
    // 不再手写 UIManager 覆盖 / applyColors / setTheme：
    // 旧版手动深色主题在 Windows 系统 L&F 下对 JFileChooser、JComboBox 弹出层、TitledBorder 等
    // 支持很差（见截图效果差的问题），已整体迁移到 FlatLaf（IntelliJ 风格 Light/Dark 主题）。
    // 运行时切换只需调 FlatLightLaf/FlatDarkLaf.setup() + updateComponentTreeUI，无需任何颜色代码。

    private static final Path THEME_PREF =
        Paths.get(System.getProperty("user.home"), ".docxmerger", "gui_theme.txt");

    /** 运行时切换 FlatLaf 主题：重新 setup + 刷新整棵组件树 */
    private void applyTheme(boolean dark) {
        try {
            if (dark) FlatDarkLaf.setup(); else FlatLightLaf.setup();
        } catch (Exception ignored) {}
        SwingUtilities.updateComponentTreeUI(this);
        // 刷新后重新挂一遍 log appender 无关，但 scroll/tree 等内部组件也需 update
        for (java.awt.Window w : java.awt.Window.getWindows()) {
            SwingUtilities.updateComponentTreeUI(w);
        }
        refreshOverlayTheme();
        saveThemePref(dark);
        log(Messages.get("log.themeChanged",
            dark ? Messages.get("menu.theme.dark") : Messages.get("menu.theme.light")));
    }

    private static boolean loadThemePref() {
        try {
            if (Files.exists(THEME_PREF)) {
                String s = new String(Files.readAllBytes(THEME_PREF), StandardCharsets.UTF_8).trim();
                return "dark".equalsIgnoreCase(s);
            }
        } catch (Exception ignored) {}
        return false;
    }

    private void saveThemePref(boolean dark) {
        try {
            THEME_PREF.toFile().getParentFile().mkdirs();
            Files.write(THEME_PREF, (dark ? "dark" : "light").getBytes(StandardCharsets.UTF_8));
        } catch (Exception ignored) {}
    }

    // ===================== 多语言切换 =====================

    /** 源/目标侧的名称（用于动态文案），随当前语言。 */
    private static String sideName(boolean isSource) {
        return Messages.get(isSource ? "lint.side.source" : "lint.side.target");
    }

    /** 切换语言：保存界面状态 → 用新 Locale 重建整个窗口，保留已打开的文档与规则。 */
    private void switchLanguage(Locale l) {
        if (l.equals(Messages.getLocale())) return;
        State s = new State();
        s.sourcePath = sourcePath;
        s.effectiveSourcePath = effectiveSourcePath;
        s.targetPath = targetPath;
        s.effectiveTargetPath = effectiveTargetPath;
        s.batchTargets = new ArrayList<>(batchTargets);
        s.rules = new ArrayList<>();
        for (GuiRule r : rules) {
            s.rules.add(new GuiRule(r.sourceNumber, r.sourceTitle,
                r.targetNumber, r.targetTitle, r.mode));
        }
        s.sourceRoot = sourceRoot;
        s.targetRoot = targetRoot;
        s.sourceMaxLevel = sourceMaxLevel;
        s.targetMaxLevel = targetMaxLevel;
        s.sourceQuery = sourceQuery;
        s.targetQuery = targetQuery;
        s.lintSide = lintSide;
        s.showDiagPanel = showDiagPanel;
        s.logText = logArea.getText();
        s.sourceFindings = new ArrayList<>(sourceFindings);
        s.targetFindings = new ArrayList<>(targetFindings);
        s.sourceStatusText = sourceStatus.getText();
        s.targetStatusText = targetStatus.getText();
        State.saved = s;

        dispose();
        Messages.setLocale(l);
        SwingUtilities.invokeLater(() -> {
            MergeGuiApp app = new MergeGuiApp();
            app.restoreState();
            app.attachLogAppender();
            app.setLocationRelativeTo(null);
            app.setVisible(true);
        });
    }

    /** 重建窗口后恢复语言切换前保存的状态。 */
    private void restoreState() {
        State s = State.saved;
        if (s == null) return;
        sourcePath = s.sourcePath;
        effectiveSourcePath = s.effectiveSourcePath;
        targetPath = s.targetPath;
        effectiveTargetPath = s.effectiveTargetPath;
        batchTargets.addAll(s.batchTargets);
        rules.clear();
        rules.addAll(s.rules);
        ruleModel.fireTableDataChanged();
        sourceRoot = s.sourceRoot;
        targetRoot = s.targetRoot;
        sourceMaxLevel = s.sourceMaxLevel;
        targetMaxLevel = s.targetMaxLevel;
        sourceQuery = s.sourceQuery;
        targetQuery = s.targetQuery;
        lintSide = s.lintSide;
        showDiagPanel = s.showDiagPanel;
        if (miShowDiag != null) miShowDiag.setSelected(showDiagPanel);
        if (tabs != null) tabs.setVisible(showDiagPanel);
        logArea.setText(s.logText);
        sourceFindings.addAll(s.sourceFindings);
        targetFindings.addAll(s.targetFindings);
        sourceStatus.setText(s.sourceStatusText);
        targetStatus.setText(s.targetStatusText);
        refreshRecents();
        updateTargetCount();
        renderTrees();
        if (!sourceFindings.isEmpty() || !targetFindings.isEmpty()) refreshLintPanel();
        updateOpenOutputEnabled();
        log(Messages.get("lang.switch." + Messages.getLocale().getLanguage()));
    }

    /** 语言切换时跨实例传递的界面状态。 */
    private static class State {
        static State saved;
        Path sourcePath, effectiveSourcePath, targetPath, effectiveTargetPath;
        List<Path> batchTargets = new ArrayList<>();
        List<GuiRule> rules = new ArrayList<>();
        SectionNode sourceRoot, targetRoot;
        int sourceMaxLevel, targetMaxLevel;
        String sourceQuery = "", targetQuery = "";
        int lintSide;
        boolean showDiagPanel;
        String logText = "";
        List<LintFinding> sourceFindings = new ArrayList<>();
        List<LintFinding> targetFindings = new ArrayList<>();
        String sourceStatusText = " ", targetStatusText = " ";
    }

    // ===================== 日志 / 工具 =====================

    private void log(String s) {
        String ts = new SimpleDateFormat("HH:mm:ss").format(new Date());
        logArea.append("[" + ts + "] " + s + "\n");
        logArea.setCaretPosition(logArea.getDocument().getLength());
    }

    private void attachLogAppender() {
        try {
            ch.qos.logback.classic.LoggerContext ctx =
                (ch.qos.logback.classic.LoggerContext) LoggerFactory.getILoggerFactory();
            GuiLogAppender app = new GuiLogAppender(logArea);
            app.setContext(ctx);
            app.setName("gui-appender");
            app.start();
            ch.qos.logback.classic.Logger engineLogger =
                (ch.qos.logback.classic.Logger) LoggerFactory.getLogger("com.docxmerger");
            engineLogger.addAppender(app);
        } catch (Throwable t) {
            // 无 logback 绑定时静默降级（合并仍可用，只是没有实时日志）
        }
    }

    private void openOutputDir() {
        String out = outputField.getText().trim();
        if (out.isEmpty()) {
            JOptionPane.showMessageDialog(this, Messages.get("dlg.openDir.empty"), Messages.get("dlg.openDir.title"),
                JOptionPane.WARNING_MESSAGE);
            return;
        }
        File dir = new File(out).getParentFile();
        if (dir == null || !dir.exists()) {
            JOptionPane.showMessageDialog(this,
                Messages.get("dlg.openDir.missing", dir == null ? out : dir.getAbsolutePath()),
                Messages.get("dlg.openDir.title"), JOptionPane.WARNING_MESSAGE);
            log(Messages.get("log.openDirFail", dir == null ? out : dir.getAbsolutePath()));
            return;
        }
        try {
            if (Desktop.isDesktopSupported() && Desktop.getDesktop().isSupported(Desktop.Action.OPEN)) {
                Desktop.getDesktop().open(dir);
                log(Messages.get("log.openDirOk", dir.getAbsolutePath()));
                return;
            }
        } catch (Exception e) {
            log(Messages.get("log.desktopOpenFail", e.getClass().getSimpleName() + ": " + e.getMessage()));
        }
        // 兜底：直接调系统资源管理器。Windows 用 explorer，macOS 用 open，Linux 尝试 xdg-open
        try {
            String os = System.getProperty("os.name", "").toLowerCase();
            ProcessBuilder pb;
            if (os.contains("win")) {
                pb = new ProcessBuilder("explorer.exe", dir.getAbsolutePath());
            } else if (os.contains("mac")) {
                pb = new ProcessBuilder("open", dir.getAbsolutePath());
            } else {
                pb = new ProcessBuilder("xdg-open", dir.getAbsolutePath());
            }
            pb.start();
            log(Messages.get("log.openDirOk2", dir.getAbsolutePath()));
        } catch (Exception e) {
            JOptionPane.showMessageDialog(this,
                Messages.get("dlg.openDir.fail", dir.getAbsolutePath(), e.getMessage()),
                Messages.get("dlg.openDir.title2"), JOptionPane.ERROR_MESSAGE);
            log(Messages.get("log.openDirFail2", e.getMessage()));
        }
    }

    /** 根据输出路径的父目录是否存在来启用/禁用 openOutBtn，路径变更时实时刷新 */
    private void updateOpenOutputEnabled() {
        String out = outputField.getText().trim();
        boolean ok = false;
        if (!out.isEmpty()) {
            File dir = new File(out).getParentFile();
            ok = dir != null && dir.exists();
        }
        openOutBtn.setEnabled(ok);
        openOutBtn.setToolTipText(ok ? Messages.get("btn.openOutput.tip") : Messages.get("btn.openOutput.tip.disabled"));
    }

    private static String humanSize(long bytes) {
        if (bytes >= 1024L * 1024 * 1024) return String.format("%.1f GB", bytes / (1024.0 * 1024 * 1024));
        if (bytes >= 1024L * 1024) return String.format("%.0f MB", bytes / (1024.0 * 1024));
        if (bytes >= 1024) return String.format("%.0f KB", bytes / 1024.0);
        return bytes + " B";
    }

    // ===================== 预检诊断（lint，支持源/目标两侧） =====================

    /** 构建「预检诊断」标签页：诊断对象切换 + 摘要 + 一键降级按钮 + 发现项表格 */
    private JPanel buildLintPanel() {
        JPanel p = new JPanel(new BorderLayout(0, 6));
        JPanel head = new JPanel(new FlowLayout(FlowLayout.LEFT, 6, 2));
        head.add(new JLabel(Messages.get("lint.side.label")));
        head.add(lintSideCombo);
        head.add(lintSummary);
        head.add(lintFixBtn);
        lintFixBtn.setEnabled(false);
        lintSideCombo.addActionListener(e -> refreshLintPanel());
        p.add(head, BorderLayout.NORTH);

        lintTable.setModel(lintModel);
        lintTable.setFont(lintTable.getFont().deriveFont(12f));
        lintTable.setAutoResizeMode(JTable.AUTO_RESIZE_LAST_COLUMN);
        if (lintTable.getColumnModel().getColumnCount() > 4) {
            lintTable.getColumnModel().getColumn(2).setMaxWidth(60);
            lintTable.getColumnModel().getColumn(3).setMaxWidth(70);
            lintTable.getColumnModel().getColumn(4).setMaxWidth(70);
        }
        // 行着色：WARNING（误标正文标题）用警示红，INFO（提示）用灰
        lintTable.setDefaultRenderer(Object.class, new DefaultTableCellRenderer() {
            @Override
            public Component getTableCellRendererComponent(JTable t, Object v, boolean sel,
                                                           boolean foc, int r, int c) {
                super.getTableCellRendererComponent(t, v, sel, foc, r, c);
                if (!sel && r < currentFindings().size()) {
                    LintFinding.Severity sev = currentFindings().get(r).severity;
                    setForeground(sev == LintFinding.Severity.WARNING
                        ? new Color(0xC0, 0x39, 0x2B) : Color.GRAY);
                }
                return this;
            }
        });
        JScrollPane sp = new JScrollPane(lintTable);
        p.add(sp, BorderLayout.CENTER);
        return p;
    }

    /** 当前诊断页显示的发现项列表（随「诊断对象」下拉切换） */
    private List<LintFinding> currentFindings() {
        return lintSide == 0 ? sourceFindings : targetFindings;
    }

    /** 按当前诊断对象刷新表格、摘要与"降级"按钮可用性 */
    private void refreshLintPanel() {
        lintModel.fireTableDataChanged();
        List<LintFinding> fs = currentFindings();
        long warn = fs.stream().filter(f -> f.severity == LintFinding.Severity.WARNING).count();
        long info = fs.size() - warn;
        String side = sideName(lintSide == 0);
        lintSummary.setForeground(warn > 0 ? new Color(0xC0, 0x39, 0x2B) : new Color(0x3B, 0x6D, 0x11));
        lintSummary.setText(Messages.get("lint.summary.fmt", side, fs.size(), warn, info));
        lintFixBtn.setEnabled(warn > 0);
    }

    /** 运行预检（lint）：isSource=true 扫源文档，false 扫目标文档 */
    private void runLint(boolean isSource) {
        Path src = isSource
            ? (effectiveSourcePath != null ? effectiveSourcePath : sourcePath)
            : (effectiveTargetPath != null ? effectiveTargetPath : targetPath);
        if (src == null) { JOptionPane.showMessageDialog(this,
            isSource ? Messages.get("msg.selectSourceFirst") : Messages.get("msg.selectTargetFirst")); return; }
        JButton btn = isSource ? lintBtn : targetLintBtn;
        String side = sideName(isSource);
        btn.setEnabled(false);
        boolean show = (isSource ? lintSide == 0 : lintSide == 1);
        if (show) {
            lintSummary.setForeground(Color.GRAY);
            lintSummary.setText(Messages.get("lint.summary.running", side));
        }
        new SwingWorker<Void, Void>() {
            @Override
            protected Void doInBackground() throws Exception {
                if (isSource) closeLintDoc(); else closeTargetLintDoc();
                // 刻意不用 try-with-resources：需保留文档打开状态供「一键降级」回写
                XWPFDocument doc = new XWPFDocument(new FileInputStream(src.toFile()));
                if (isSource) sourceLintDoc = doc; else targetLintDoc = doc;
                List<LintFinding> fs = DocxLinter.lint(doc);
                List<LintFinding> dst = isSource ? sourceFindings : targetFindings;
                dst.clear();
                dst.addAll(fs);
                return null;
            }
            @Override
            protected void done() {
                btn.setEnabled(true);
                try {
                    get();
                } catch (Exception e) {
                    if (isSource) closeLintDoc(); else closeTargetLintDoc();
                    if (show) {
                        lintSummary.setForeground(Color.RED);
                        lintSummary.setText(Messages.get("lint.summary.failed", side, e.getMessage()));
                    }
                    return;
                }
                List<LintFinding> fs = isSource ? sourceFindings : targetFindings;
                long warn = fs.stream().filter(f -> f.severity == LintFinding.Severity.WARNING).count();
                long info = fs.size() - warn;
                log(Messages.get("lint.done.fmt", side, fs.size(), warn, info));
                if (show) refreshLintPanel();
            }
        }.execute();
    }

    /** 一键降级：复用预检打开的文档，把误标正文标题就地降级为 outlineLvl=9，写临时副本并重载章节树 */
    private void applyLintFix() {
        boolean isSource = lintSide == 0;
        XWPFDocument doc = isSource ? sourceLintDoc : targetLintDoc;
        List<LintFinding> fs = isSource ? sourceFindings : targetFindings;
        String side = sideName(isSource);
        if (doc == null) { JOptionPane.showMessageDialog(this, Messages.get("msg.needLintFirst", side)); return; }
        long warn = fs.stream().filter(f -> f.severity == LintFinding.Severity.WARNING).count();
        if (warn == 0) { JOptionPane.showMessageDialog(this, Messages.get("msg.noDowngrade")); return; }
        lintFixBtn.setEnabled(false);
        boolean show = (isSource ? lintSide == 0 : lintSide == 1);
        if (show) {
            lintSummary.setForeground(Color.GRAY);
            lintSummary.setText(Messages.get("lint.downgrading"));
        }
        new SwingWorker<Path, Void>() {
            @Override
            protected Path doInBackground() throws Exception {
                int fixed = DocxLinter.normalize(doc, fs);
                Path base = isSource
                    ? (effectiveSourcePath != null ? effectiveSourcePath : sourcePath)
                    : (effectiveTargetPath != null ? effectiveTargetPath : targetPath);
                Path tmp = Paths.get(System.getProperty("java.io.tmpdir"), "docx_merger_gui_norm",
                    base.getFileName().toString().replaceAll("(?i)\\.docx$", "_lintfix.docx"));
                tmp.toFile().getParentFile().mkdirs();
                try (java.io.FileOutputStream fos = new java.io.FileOutputStream(tmp.toFile())) {
                    doc.write(fos);
                }
                doc.close();
                if (isSource) sourceLintDoc = null; else targetLintDoc = null;
                log(Messages.get("log.downgraded", fixed, tmp.getFileName()));
                return tmp;
            }
            @Override
            protected void done() {
                try {
                    Path tmp = get();
                    if (isSource) {
                        effectiveSourcePath = tmp;
                        normalizeOnRun.setSelected(true);
                        sourceStatus.setForeground(new Color(0x3B, 0x6D, 0x11));
                        sourceStatus.setText(Messages.get("status.downgraded"));
                        loadTree(tmp, true);
                    } else {
                        effectiveTargetPath = tmp;
                        targetStatus.setForeground(new Color(0x3B, 0x6D, 0x11));
                        targetStatus.setText(Messages.get("status.downgraded"));
                        loadTree(tmp, false);
                    }
                    runLint(isSource); // 重新预检验证膨胀已消除
                } catch (Exception e) {
                    if (show) {
                        lintSummary.setForeground(Color.RED);
                        lintSummary.setText(Messages.get("lint.downgrade.failed", e.getMessage()));
                    }
                    lintFixBtn.setEnabled(true);
                }
            }
        }.execute();
    }

    private void closeLintDoc() {
        if (sourceLintDoc != null) {
            try { sourceLintDoc.close(); } catch (Exception ignored) {}
            sourceLintDoc = null;
        }
    }

    private void closeTargetLintDoc() {
        if (targetLintDoc != null) {
            try { targetLintDoc.close(); } catch (Exception ignored) {}
            targetLintDoc = null;
        }
    }

    private class LintTableModel extends AbstractTableModel {
        private final String[] COLS = { Messages.get("lint.col.severity"), Messages.get("lint.col.type"),
            Messages.get("lint.col.para"), Messages.get("lint.col.declared"),
            Messages.get("lint.col.nesting"), Messages.get("lint.col.text") };
        @Override public int getRowCount() { return currentFindings().size(); }
        @Override public int getColumnCount() { return COLS.length; }
        @Override public String getColumnName(int c) { return COLS[c]; }
        @Override public Object getValueAt(int r, int c) {
            LintFinding f = currentFindings().get(r);
            switch (c) {
                case 0: return f.severity.name();
                case 1: return f.type == LintFinding.Type.MISLABELED_BODY_HEADING
                    ? Messages.get("lint.type.mislabeled") : Messages.get("lint.type.noOutline");
                case 2: return f.paragraphIndex;
                case 3: return f.declaredLevel;
                case 4: return f.nestingDepth;
                case 5: {
                    String t = f.text == null ? "" : f.text.trim();
                    return t.length() > 50 ? t.substring(0, 50) + "…" : t;
                }
                default: return "";
            }
        }
    }

    // ===================== 内部类 =====================

    private static class SimpleDocListener implements DocumentListener {
        private final Runnable r;
        SimpleDocListener(Runnable r) { this.r = r; }
        @Override public void insertUpdate(DocumentEvent e) { r.run(); }
        @Override public void removeUpdate(DocumentEvent e) { r.run(); }
        @Override public void changedUpdate(DocumentEvent e) { r.run(); }
    }

    private class RuleTableModel extends AbstractTableModel {
        private final String[] COLS = { Messages.get("rules.col.source"), Messages.get("rules.col.target"),
            Messages.get("rules.col.mode"), Messages.get("rules.col.action") };
        @Override public int getRowCount() { return rules.size(); }
        @Override public int getColumnCount() { return COLS.length; }
        @Override public String getColumnName(int c) { return COLS[c]; }
        @Override public boolean isCellEditable(int r, int c) { return c == 3; }
        @Override public Object getValueAt(int r, int c) {
            GuiRule rule = rules.get(r);
            switch (c) {
                case 0: return rule.sourceNumber + "  " + rule.sourceTitle;
                case 1: return rule.targetNumber + "  " + rule.targetTitle;
                case 2: return rule.mode == MergeRule.InsertMode.SIBLING
                    ? Messages.get("rules.mode.sibling") : Messages.get("rules.mode.child");
                case 3: return Messages.get("rules.delete");
                default: return "";
            }
        }
    }

    private static class GuiRule {
        final String sourceNumber, sourceTitle, targetNumber, targetTitle;
        final MergeRule.InsertMode mode;
        GuiRule(String sN, String sT, String tN, String tT, MergeRule.InsertMode m) {
            this.sourceNumber = sN; this.sourceTitle = sT;
            this.targetNumber = tN; this.targetTitle = tT; this.mode = m;
        }
    }
}
