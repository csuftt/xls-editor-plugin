package com.csuftt.xlseditor;

import com.intellij.openapi.fileEditor.FileEditor;
import com.intellij.openapi.fileEditor.FileEditorState;
import com.intellij.openapi.fileEditor.FileEditorStateLevel;
import com.intellij.openapi.util.Key;
import com.intellij.openapi.util.UserDataHolderBase;
import com.intellij.openapi.vfs.VirtualFile;
import org.jetbrains.annotations.NotNull;
import org.jetbrains.annotations.Nullable;

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import javax.swing.border.MatteBorder;
import javax.swing.table.JTableHeader;
import javax.swing.table.TableColumn;
import java.awt.*;
import java.awt.event.ComponentAdapter;
import java.awt.event.ComponentEvent;
import java.awt.event.FocusAdapter;
import java.awt.event.FocusEvent;
import java.awt.event.InputEvent;
import java.awt.event.KeyEvent;
import java.awt.event.MouseAdapter;
import java.awt.event.MouseEvent;
import java.awt.event.WindowAdapter;
import java.awt.event.WindowEvent;
import javax.swing.event.DocumentEvent;
import javax.swing.event.DocumentListener;
import java.beans.PropertyChangeEvent;
import java.beans.PropertyChangeListener;
import java.io.IOException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

public final class XlsFileEditor implements FileEditor {
    private static final String MODIFIED_PROPERTY = "modified";
    private static final int FORMULA_MIN_HEIGHT = 26;
    private static final int FORMULA_MAX_HEIGHT = 140;
    private static final int FORMULA_SCROLL_THRESHOLD = 96;

    private final VirtualFile file;
    // IDEA 始终持有 host，只有工作区 root 在两个窗口之间移动。
    private final JPanel host = new JPanel(new BorderLayout());
    private final JPanel root = new JPanel(new BorderLayout());
    private final FullscreenController fullscreen;
    private final Runnable selectEditorTab;
    private boolean switchingWindow;
    private final Action fullscreenEscape = new AbstractAction() {
        @Override public boolean isEnabled() { return !disposed && fullscreen.isFullscreen(); }

        @Override public void actionPerformed(java.awt.event.ActionEvent event) {
            if (!isEnabled()) return;
            MenuSelectionManager menus = MenuSelectionManager.defaultManager();
            if (menus.getSelectedPath().length > 0) {
                menus.clearSelectedPath();
                return;
            }
            for (SheetTab tab : sheetTabs) {
                if (tab.table.isEditing()) {
                    tab.table.getCellEditor().cancelCellEditing();
                    tab.table.requestFocusInWindow();
                    return;
                }
            }
            if (draftChanged) revertFormulaBar();
            else setFullscreen(false);
        }
    };
    private final JTabbedPane tabs = new JTabbedPane();
    private final SheetTabBar sheetBar = new SheetTabBar(this::selectSheet, this::addSheet, this::deleteSheet);
    private final ToolbarPanel toolbar = new ToolbarPanel();
    private final JButton saveButton = new JButton("保存");
    private final JButton reloadButton = new JButton("重新加载");
    private final JButton undoButton = new JButton("撤销");
    private final JButton redoButton = new JButton("重做");
    private final JButton fullscreenButton = new JButton();
    private final JToggleButton wrapTextButton = new JToggleButton("自动换行");
    private final JLabel status = new JLabel("就绪");
    private final JLabel notice = new JLabel(" ");
    private final JLabel addressLabel = new JLabel(" ");
    private final JLabel selectionInfo = new JLabel(" ");
    private final JTextArea formulaArea = new JTextArea(1, 24);
    private final JScrollPane formulaScroll = new JScrollPane(formulaArea);
    private final JPanel formulaPanel = new JPanel(new BorderLayout(6, 0));
    private int formulaHeight = FORMULA_MIN_HEIGHT;
    private boolean heightUpdateQueued;
    private final List<PropertyChangeListener> listeners = new ArrayList<>();
    private final UserDataHolderBase userData = new UserDataHolderBase();
    private final EditHistory history = new EditHistory();
    private final List<SheetTab> sheetTabs = new ArrayList<>();

    private WorkbookService service;
    private boolean readOnly;
    private boolean loading;
    private boolean disposed;
    private boolean updatingFormula;
    private ActiveCell formulaTarget;
    private String originalInput = "";
    private boolean draftChanged;
    private boolean refreshing;
    private boolean externalConflict;
    private Window owner;
    private final WindowAdapter activation = new WindowAdapter() {
        @Override public void windowActivated(WindowEvent event) {
            if (root.isShowing()) checkExternalChange();
        }
    };
    private boolean lastModifiedNotified;
    private String openError;

    private record ViewState(int sheetIndex, int selectedRow, int selectedColumn,
                             int topRow, int topRowOffset, int leftColumn, int leftColumnOffset,
                             int horizontalPosition, int verticalPosition,
                             int paneWidth, int paneHeight,
                             MergedCellTable.AxisSelection axisSelection) { }

    private static final class SheetTab {
        final int sheetIndex;
        final SheetTableModel model;
        final MergedCellTable table;
        final SheetRowHeader rowHeader;
        final JScrollPane scrollPane;
        final JScrollBar verticalScrollBar;
        final JScrollBar horizontalScrollBar;

        SheetTab(int sheetIndex, SheetTableModel model, MergedCellTable table,
                 SheetRowHeader rowHeader, JScrollPane scrollPane) {
            this.sheetIndex = sheetIndex;
            this.model = model;
            this.table = table;
            this.rowHeader = rowHeader;
            this.scrollPane = scrollPane;
            this.verticalScrollBar = scrollPane.getVerticalScrollBar();
            this.horizontalScrollBar = scrollPane.getHorizontalScrollBar();
        }
    }

    public XlsFileEditor(@NotNull VirtualFile file) {
        this(file, FullscreenController.defaultFactory(), () -> { });
    }

    XlsFileEditor(@NotNull VirtualFile file, FullscreenController.Factory windows, Runnable selectEditorTab) {
        this.file = file;
        this.selectEditorTab = selectEditorTab;
        host.setBackground(XlsTheme.SURFACE);
        host.add(root, BorderLayout.CENTER);
        fullscreen = new FullscreenController(host, root, file.getName(), () -> setFullscreen(false), windows);
        buildUi();
        root.addHierarchyListener(event -> {
            Window window = !disposed && root.isShowing() ? SwingUtilities.getWindowAncestor(root) : null;
            if (window == owner) return;
            if (owner != null) owner.removeWindowListener(activation);
            owner = window;
            if (owner != null) owner.addWindowListener(activation);
        });
        if (!file.isInLocalFileSystem()) {
            showOpenError("Excel 编辑器只支持本地文件");
            return;
        }
        try {
            service = WorkbookService.open(Path.of(file.getPath()));
            refreshReadOnlyState();
            rebuildTabs();
            updateNotice();
            setStatus("就绪");
        } catch (Exception ex) {
            showOpenError("无法打开 Excel 文件: " + safeMessage(ex));
        }
    }

    private static String safeMessage(Throwable ex) {
        String message = ex.getMessage();
        return message == null || message.isBlank() ? ex.getClass().getSimpleName() : message;
    }

    private void buildUi() {
        root.setBackground(XlsTheme.SURFACE);
        root.setOpaque(true);
        toolbar.setBackground(XlsTheme.CHROME);
        toolbar.setBorder(new MatteBorder(0, 0, 1, 0, XlsTheme.BORDER));
        toolbar.add(saveButton);
        toolbar.add(reloadButton);
        toolbar.add(toolbarSeparator());
        toolbar.add(undoButton);
        toolbar.add(redoButton);
        toolbar.add(toolbarSeparator());
        toolbar.add(wrapTextButton);
        for (AbstractButton button : List.of(saveButton, reloadButton, undoButton, redoButton,
                wrapTextButton)) {
            XlsTheme.styleButton(button);
        }
        saveButton.setToolTipText("保存回原文件（Ctrl+S）");
        reloadButton.setToolTipText("从磁盘重新加载");
        undoButton.setToolTipText("撤销（Ctrl+Z）");
        redoButton.setToolTipText("重做（Ctrl+Y）");
        wrapTextButton.setToolTipText("对选中的单元格启用或取消自动换行");
        XlsTheme.styleButton(fullscreenButton);
        fullscreenButton.setText("");
        fullscreenButton.setIcon(new FullscreenIcon());
        fullscreenButton.putClientProperty("xls.role", "fullscreen");
        fullscreenButton.setPreferredSize(new Dimension(32, 32));
        fullscreenButton.setToolTipText("在当前显示器全屏显示工作簿");
        fullscreenButton.putClientProperty("accessibleName", "全屏");
        fullscreenButton.putClientProperty("accessibleDescription", "在当前显示器进入或退出全屏");
        fullscreenButton.setFocusable(false);
        fullscreenButton.setRequestFocusEnabled(false);
        fullscreenButton.setBorder(BorderFactory.createCompoundBorder(
                new LineBorder(XlsTheme.BORDER, 1, true), new EmptyBorder(2, 7, 2, 7)));
        fullscreenButton.setContentAreaFilled(true);
        fullscreenButton.setOpaque(true);
        saveButton.addActionListener(e -> saveAsync());
        reloadButton.addActionListener(e -> reloadAsync());
        undoButton.addActionListener(e -> undo());
        redoButton.addActionListener(e -> redo());
        wrapTextButton.addActionListener(e -> toggleWrapText());
        fullscreenButton.addActionListener(e -> setFullscreen(!fullscreen.isFullscreen()));
        root.getInputMap(JComponent.WHEN_ANCESTOR_OF_FOCUSED_COMPONENT)
                .put(KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0), "xlsFullscreenEscape");
        root.getActionMap().put("xlsFullscreenEscape", fullscreenEscape);

        JPanel top = new JPanel(new BorderLayout());
        top.setBackground(XlsTheme.SURFACE);
        top.setOpaque(true);
        top.add(toolbar, BorderLayout.NORTH);

        notice.setOpaque(true);
        notice.setFont(XlsTheme.UI_FONT);
        notice.setBackground(XlsTheme.NOTICE_BACKGROUND);
        notice.setForeground(XlsTheme.NOTICE_FOREGROUND);
        notice.setBorder(new EmptyBorder(3, 8, 3, 8));
        notice.setVisible(false);

        addressLabel.setPreferredSize(new Dimension(84, 26));
        JPanel nameBox = new JPanel(new FlowLayout(FlowLayout.LEFT, 0, 0));
        nameBox.setOpaque(false);
        nameBox.add(addressLabel);

        XlsTheme.styleTextArea(formulaArea);
        formulaArea.setLineWrap(false);
        formulaArea.setWrapStyleWord(false);
        formulaArea.setToolTipText("完整值与公式栏；Enter 提交，Shift+Enter 换行，Esc 还原");
        formulaScroll.setViewportView(formulaArea);
        XlsTheme.styleScrollPane(formulaScroll);
        formulaScroll.setBorder(new LineBorder(XlsTheme.BORDER, 1));
        formulaScroll.setPreferredSize(new Dimension(120, FORMULA_MIN_HEIGHT));
        formulaScroll.setMinimumSize(new Dimension(120, FORMULA_MIN_HEIGHT));
        formulaScroll.setMaximumSize(new Dimension(Integer.MAX_VALUE, FORMULA_MAX_HEIGHT));
        formulaScroll.setVerticalScrollBarPolicy(ScrollPaneConstants.VERTICAL_SCROLLBAR_NEVER);
        formulaScroll.setHorizontalScrollBarPolicy(ScrollPaneConstants.HORIZONTAL_SCROLLBAR_AS_NEEDED);

        formulaPanel.setBackground(XlsTheme.SURFACE);
        formulaPanel.setMinimumSize(new Dimension(0, FORMULA_MIN_HEIGHT + 12));
        formulaPanel.setPreferredSize(new Dimension(0, FORMULA_MIN_HEIGHT + 12));
        formulaPanel.setBorder(BorderFactory.createCompoundBorder(
                new MatteBorder(0, 0, 1, 0, XlsTheme.BORDER),
                new EmptyBorder(4, 8, 4, 8)));
        formulaPanel.add(nameBox, BorderLayout.WEST);
        formulaPanel.add(formulaScroll, BorderLayout.CENTER);
        formulaPanel.add(fullscreenButton, BorderLayout.EAST);
        formulaArea.setRows(1);
        InputMap formulaInput = formulaArea.getInputMap(JComponent.WHEN_FOCUSED);
        ActionMap formulaActions = formulaArea.getActionMap();
        Action commitFormulaAction = new AbstractAction() {
            @Override public void actionPerformed(java.awt.event.ActionEvent e) { commitFormulaBar(); }
        };
        formulaInput.put(KeyStroke.getKeyStroke(KeyEvent.VK_ENTER, 0), "commitFormulaBar");
        formulaActions.put("commitFormulaBar", commitFormulaAction);
        formulaArea.getActionMap().put("commitFormulaBar", commitFormulaAction);
        bind(formulaInput, formulaActions, KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0),
                "revertFormulaBar", e -> {
                    if (fullscreenEscape.isEnabled()) fullscreenEscape.actionPerformed(e);
                    else revertFormulaBar();
                });
        formulaActions.put("revertFormulaBar", new AbstractAction() {
            @Override public void actionPerformed(java.awt.event.ActionEvent e) { revertFormulaBar(); }
        });
        formulaInput.put(KeyStroke.getKeyStroke(KeyEvent.VK_ENTER, InputEvent.SHIFT_DOWN_MASK),
                javax.swing.text.DefaultEditorKit.insertBreakAction);
        bind(formulaInput, formulaActions, KeyStroke.getKeyStroke(KeyEvent.VK_S, InputEvent.CTRL_DOWN_MASK),
                "xlsSave", e -> saveAsync());
        formulaPanel.addComponentListener(new ComponentAdapter() {
            @Override public void componentResized(ComponentEvent event) {
                queueFormulaHeightUpdate();
            }
        });
        formulaScroll.addComponentListener(new ComponentAdapter() {
            @Override public void componentResized(ComponentEvent event) {
                queueFormulaHeightUpdate();
            }
        });
        formulaArea.getDocument().addDocumentListener(new DocumentListener() {
            @Override public void insertUpdate(DocumentEvent e) { changed(); }
            @Override public void removeUpdate(DocumentEvent e) { changed(); }
            @Override public void changedUpdate(DocumentEvent e) { changed(); }
            private void changed() {
                if (updatingFormula || formulaTarget == null || isEditingBlocked()) return;
                boolean changed = !originalInput.equals(formulaArea.getText());
                queueFormulaHeightUpdate();
                if (draftChanged == changed) return;
                draftChanged = changed;
                syncModifiedState();
                setStatus(changed ? "正在编辑公式栏" : "就绪");
            }
        });
        formulaArea.getInputMap(JComponent.WHEN_FOCUSED)
                .put(KeyStroke.getKeyStroke(KeyEvent.VK_ENTER, 0), "commitFormulaBar");
        formulaArea.addFocusListener(new FocusAdapter() {
            @Override public void focusLost(FocusEvent e) {
                if (!updatingFormula && formulaArea.isEditable() && service != null) {
                    commitFormulaBarSilently();
                }
            }
        });

        JPanel header = new JPanel(new BorderLayout());
        header.setBackground(XlsTheme.SURFACE);
        header.setOpaque(true);
        header.add(notice, BorderLayout.NORTH);
        header.add(formulaPanel, BorderLayout.CENTER);
        top.add(header, BorderLayout.CENTER);
        root.add(top, BorderLayout.NORTH);

        XlsTheme.styleContentOnlyTabbedPane(tabs);
        tabs.setTabPlacement(SwingConstants.BOTTOM);
        root.add(tabs, BorderLayout.CENTER);

        status.setFont(XlsTheme.UI_FONT);
        status.setForeground(XlsTheme.MUTED);
        selectionInfo.setFont(XlsTheme.UI_FONT);
        selectionInfo.setForeground(XlsTheme.MUTED);
        selectionInfo.setHorizontalAlignment(SwingConstants.RIGHT);
        JPanel statusBar = new JPanel(new BorderLayout(12, 0));
        statusBar.setBackground(XlsTheme.CHROME);
        statusBar.setOpaque(true);
        statusBar.setBorder(BorderFactory.createCompoundBorder(
                new MatteBorder(1, 0, 0, 0, XlsTheme.BORDER),
                new EmptyBorder(3, 8, 3, 8)));
        statusBar.add(status, BorderLayout.WEST);
        statusBar.add(selectionInfo, BorderLayout.CENTER);
        JPanel bottom = new JPanel(new BorderLayout());
        bottom.setBackground(XlsTheme.CHROME);
        bottom.setOpaque(true);
        bottom.add(sheetBar, BorderLayout.NORTH);
        bottom.add(statusBar, BorderLayout.SOUTH);
        root.add(bottom, BorderLayout.SOUTH);

        tabs.addChangeListener(e -> {
            sheetBar.setSelectedIndex(tabs.getSelectedIndex());
            updateFormulaBarFromSelection();
            updateWrapButtonState();
        });
        root.getAccessibleContext().setAccessibleName("Lightweight XLS Editor");
        updateActionState();
    }

    private static JComponent toolbarSeparator() {
        JComponent separator = new JComponent() {
            @Override protected void paintComponent(Graphics g) {
                g.setColor(XlsTheme.BORDER);
                int x = getWidth() / 2;
                g.drawLine(x, 4, x, Math.max(4, getHeight() - 4));
            }
        };
        separator.setOpaque(false);
        separator.setPreferredSize(new Dimension(9, 24));
        separator.setMinimumSize(new Dimension(9, 24));
        separator.setMaximumSize(new Dimension(9, 24));
        return separator;
    }

    private static final class ToolbarPanel extends JPanel {
        private int lastWidth = -1;

        ToolbarPanel() {
            super(new FlowLayout(FlowLayout.LEFT, 4, 4));
            setOpaque(true);
            setBackground(XlsTheme.CHROME);
            addComponentListener(new ComponentAdapter() {
                @Override public void componentResized(ComponentEvent e) {
                    if (getWidth() != lastWidth) {
                        lastWidth = getWidth();
                        revalidate();
                    }
                }
            });
        }

        @Override public Dimension getPreferredSize() {
            Dimension base = super.getPreferredSize();
            int width = getWidth();
            if (width <= 0 || getComponentCount() == 0) return base;
            Insets insets = getInsets();
            FlowLayout layout = (FlowLayout) getLayout();
            int hgap = layout.getHgap();
            int vgap = layout.getVgap();
            int available = Math.max(1, width - insets.left - insets.right - hgap * 2);
            int rowWidth = 0;
            int rowHeight = 0;
            int totalHeight = 0;
            for (Component component : getComponents()) {
                if (!component.isVisible()) continue;
                Dimension preferred = component.getPreferredSize();
                if (rowWidth > 0 && rowWidth + hgap + preferred.width > available) {
                    totalHeight += rowHeight + vgap;
                    rowWidth = 0;
                    rowHeight = 0;
                }
                rowWidth += (rowWidth > 0 ? hgap : 0) + preferred.width;
                rowHeight = Math.max(rowHeight, preferred.height);
            }
            totalHeight += rowHeight;
            return new Dimension(base.width, insets.top + insets.bottom + vgap * 2 + totalHeight);
        }

        @Override public Dimension getMinimumSize() {
            return new Dimension(0, getPreferredSize().height);
        }
    }

    private void showOpenError(String message) {
        openError = message;
        notice.setText(message);
        notice.setVisible(true);
        JPanel errorPanel = new JPanel(new BorderLayout());
        errorPanel.setBackground(XlsTheme.SURFACE);
        JLabel label = new JLabel("<html><body style='padding:18px'><b>无法打开工作簿</b><br><br>"
                + escapeHtml(message) + "</body></html>");
        label.setFont(XlsTheme.UI_FONT);
        label.setForeground(XlsTheme.TEXT);
        errorPanel.add(label, BorderLayout.NORTH);
        tabs.removeAll();
        tabs.addTab("打开失败", errorPanel);
        sheetBar.clear();
        formulaArea.setText("");
        formulaArea.setEditable(false);
        addressLabel.setText(" ");
        addressLabel.setToolTipText(null);
        selectionInfo.setText(" ");
        selectionInfo.setToolTipText(null);
        setStatus("打开失败");
        updateActionState();
    }

    private void refreshReadOnlyState() {
        boolean fileReadOnly = !file.isWritable();
        boolean unsupported = service != null && !service.readOnlyReasons().isEmpty();
        readOnly = fileReadOnly || unsupported;
    }

    private void updateNotice() {
        if (externalConflict) {
            notice.setText("文件已被其他程序修改。已保留本地编辑，请先复制需要的内容再重新加载。");
            notice.setVisible(true);
            return;
        }
        List<String> parts = new ArrayList<>();
        if (!file.isWritable()) parts.add("当前文件不可写");
        if (service != null && !service.readOnlyReasons().isEmpty()) {
            parts.add("检测到暂不支持安全编辑的特性：" + String.join("、", service.readOnlyReasons()));
        }
        if (parts.isEmpty()) {
            notice.setVisible(false);
            notice.setText(" ");
        } else {
            notice.setText("只读：" + String.join("；", parts) + "（已切换为只读，避免保存时丢失数据）");
            notice.setVisible(true);
        }
    }

    private void rebuildTabs() {
        rebuildTabs(tabs.getSelectedIndex());
    }

    private void rebuildTabs(int selected) {
        sheetTabs.clear();
        tabs.removeAll();
        if (service == null) {
            sheetBar.clear();
            return;
        }
        boolean cellEditable = !readOnly && !loading;
        for (WorkbookService.SheetInfo info : service.sheets()) {
            SheetTableModel model = new SheetTableModel(service, info, readOnly, this::onModelChanged);
            model.setCommitter(this::commitTableEdit);
            model.setEditable(cellEditable);
            MergedCellTable table = new MergedCellTable(model);
            SheetRowHeader rowHeader = new SheetRowHeader(table, new SheetRowHeader.Listener() {
                @Override public void commitRowHeight(int row, int oldHeightPx, int newHeightPx) {
                    commitRowHeightChange(findTab(info.index()), row, oldHeightPx, newHeightPx);
                }

                @Override public void autoFitRow(int row) {
                    XlsFileEditor.this.autoFitRow(findTab(info.index()), row);
                }
            });
            JScrollPane scrollPane = new JScrollPane(table);
            XlsTheme.styleScrollPane(scrollPane);
            scrollPane.setBorder(new MatteBorder(1, 0, 0, 0, XlsTheme.BORDER));
            scrollPane.setRowHeaderView(rowHeader);
            SheetTab tab = new SheetTab(info.index(), model, table, rowHeader, scrollPane);
            installTableInput(table, tab, info.index());
            String title = info.name() + (info.hidden() ? " (隐藏)" : "");
            sheetTabs.add(tab);
            tabs.addTab(title, scrollPane);
            table.changeSelection(0, 0, false, false);
        }
        if (tabs.getTabCount() > 0) {
            tabs.setSelectedIndex(Math.max(0, Math.min(selected, tabs.getTabCount() - 1)));
        }
        sheetBar.setSheets(service.sheets(), tabs.getSelectedIndex(), !readOnly && !loading);
        tabs.revalidate();
        root.revalidate();
        if (root.isShowing()) {
            root.doLayout();
            toolbar.doLayout();
            tabs.doLayout();
        }
        updateActionState();
        updateFormulaBarFromSelection();
    }

    private SheetTab findTab(int sheetIndex) {
        for (SheetTab tab : sheetTabs) {
            if (tab.sheetIndex == sheetIndex) return tab;
        }
        return null;
    }

    private void onModelChanged(SheetTableModel model) {
        updateFormulaBarFromSelection();
        findTab(model.sheetIndex()).table.repaint();
        setStatus("已编辑");
    }

    private void installTableInput(MergedCellTable table, SheetTab tab, int sheetIndex) {
        table.getSelectionModel().addListSelectionListener(e -> {
            if (!e.getValueIsAdjusting()) {
                updateFormulaBarFromSelection();
                updateWrapButtonState();
                table.getTableHeader().repaint();
                tab.rowHeader.repaint();
            }
        });
        table.getColumnModel().getSelectionModel().addListSelectionListener(e -> {
            if (!e.getValueIsAdjusting()) {
                updateFormulaBarFromSelection();
                updateWrapButtonState();
                table.getTableHeader().repaint();
                tab.rowHeader.repaint();
            }
        });
        installHeaderMouse(table, tab);
        new SheetPopupMenu(table, tab.rowHeader, () -> !isEditingBlocked() && file.isWritable(),
                (rows, index, count, insert) -> changeStructure(sheetIndex, rows, index, count, insert));
        InputMap input = table.getInputMap(JComponent.WHEN_FOCUSED);
        ActionMap actions = table.getActionMap();
        input.put(KeyStroke.getKeyStroke(KeyEvent.VK_ESCAPE, 0), "xlsFullscreenEscape");
        actions.put("xlsFullscreenEscape", fullscreenEscape);
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_C, InputEvent.CTRL_DOWN_MASK),
                "xlsCopy", e -> copySelection(table));
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_V, InputEvent.CTRL_DOWN_MASK),
                "xlsPaste", e -> pasteClipboard(table, tab));
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_Z, InputEvent.CTRL_DOWN_MASK),
                "xlsUndo", e -> undo());
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_Y, InputEvent.CTRL_DOWN_MASK),
                "xlsRedo", e -> redo());
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_Z,
                        InputEvent.CTRL_DOWN_MASK | InputEvent.SHIFT_DOWN_MASK),
                "xlsRedoAlt", e -> redo());
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_F2, 0),
                "xlsStartEdit", e -> startEditingSelectedCell(table));
        bind(input, actions, KeyStroke.getKeyStroke(KeyEvent.VK_S, InputEvent.CTRL_DOWN_MASK),
                "xlsSave", e -> saveAsync());
    }

    private static void bind(InputMap input, ActionMap actions, KeyStroke stroke, String name,
                             java.util.function.Consumer<java.awt.event.ActionEvent> action) {
        input.put(stroke, name);
        actions.put(name, new AbstractAction() {
            @Override public void actionPerformed(java.awt.event.ActionEvent e) { action.accept(e); }
        });
    }

    private void startEditingSelectedCell(MergedCellTable table) {
        if (isEditingBlocked()) return;
        int row = table.getSelectedRow();
        int column = table.getSelectedColumn();
        if (row >= 0 && column >= 0 && table.editCellAt(row, column)) {
            Component editor = table.getEditorComponent();
            if (editor != null) editor.requestFocusInWindow();
        }
    }

    private boolean isEditingBlocked() {
        return service == null || readOnly || loading || disposed;
    }

    private boolean commitTableEdit(SheetTableModel model, int row, int column, String input) {
        if (isEditingBlocked()) return false;
        return commitCellDirect(model.sheetIndex(), row, column, input, true);
    }

    private boolean commitCellDirect(int sheetIndex, int row, int column, String input, boolean showError) {
        if (service == null) return false;
        CellValue oldValue = service.readCell(sheetIndex, row, column);
        if (oldValue.editText().equals(input)) return false;
        try {
            service.apply(sheetIndex, row, column, input);
        } catch (RuntimeException ex) {
            if (showError) showEditError(safeMessage(ex));
            return false;
        }
        CellValue newValue = service.readCell(sheetIndex, row, column);
        history.push(new CellChange(sheetIndex, row, column, oldValue, newValue));
        syncModifiedState();
        return true;
    }

    private void toggleWrapText() {
        if (isEditingBlocked() || !finishEditing()) {
            updateWrapButtonState();
            return;
        }
        int tabIndex = tabs.getSelectedIndex();
        if (tabIndex < 0 || tabIndex >= sheetTabs.size()) {
            updateWrapButtonState();
            return;
        }
        SheetTab tab = sheetTabs.get(tabIndex);
        MergedCellTable table = tab.table;
        int[] rows = table.getSelectedRows();
        int[] columns = table.getSelectedColumns();
        if (rows.length == 0 || columns.length == 0) {
            updateWrapButtonState();
            return;
        }
        boolean allWrapped;
        try {
            allWrapped = service.allWrapText(tab.sheetIndex, rows, columns);
        } catch (RuntimeException ex) {
            showEditError(safeMessage(ex));
            updateWrapButtonState();
            return;
        }
        boolean target = !allWrapped;
        try {
            List<WorkbookService.CellWrapState> before =
                    service.changeWrapText(tab.sheetIndex, rows, columns, target);
            if (before.isEmpty()) {
                setStatus("选区无需更改自动换行");
                updateWrapButtonState();
                return;
            }
            List<WorkbookService.CellWrapState> after = new ArrayList<>(before.size());
            for (WorkbookService.CellWrapState state : before) {
                after.add(new WorkbookService.CellWrapState(state.row(), state.column(), target));
                tab.model.refreshCell(state.row(), state.column());
            }
            tab.table.repaint();
            tab.rowHeader.repaint();
            history.push(new WrapTextChange(tab.sheetIndex, before, after));
            syncModifiedState();
            setStatus((target ? "已启用" : "已取消") + "自动换行（" + before.size() + " 个单元格）");
        } catch (RuntimeException ex) {
            showEditError(safeMessage(ex));
        }
        updateWrapButtonState();
    }

    private void updateWrapButtonState() {
        boolean ready = service != null && openError == null && !loading && !disposed && !readOnly;
        int tabIndex = tabs.getSelectedIndex();
        if (!ready || tabIndex < 0 || tabIndex >= sheetTabs.size()) {
            wrapTextButton.setEnabled(false);
            wrapTextButton.setSelected(false);
            wrapTextButton.setToolTipText("对选中的单元格启用或取消自动换行");
            return;
        }
        SheetTab tab = sheetTabs.get(tabIndex);
        int[] rows = tab.table.getSelectedRows();
        int[] columns = tab.table.getSelectedColumns();
        boolean allWrapped = false;
        if (rows.length > 0 && columns.length > 0) {
            try {
                allWrapped = service.allWrapText(tab.sheetIndex, rows, columns);
            } catch (RuntimeException ignored) {
                allWrapped = false;
            }
        }
        wrapTextButton.setEnabled(true);
        wrapTextButton.setSelected(allWrapped);
        wrapTextButton.setToolTipText(allWrapped
                ? "取消所选单元格的自动换行" : "对所选单元格启用自动换行");
    }

    private void showEditError(String message) {
        setStatus("编辑失败：" + message);
        if (root.isShowing()) JOptionPane.showMessageDialog(root, message, "无法编辑单元格", JOptionPane.ERROR_MESSAGE);
        else {
            notice.setText(message);
            notice.setVisible(true);
        }
    }

    private void updateFormulaBarFromSelection() {
        if (updatingFormula || disposed) return;
        ActiveCell active = service == null || openError != null ? null : activeCell();
        // JTable 可能先改变选区，后发送失焦事件。提交目标必须是开始输入时的地址。
        if (draftChanged && (java.util.Objects.equals(active, formulaTarget) || !flushDraft())) return;
        updatingFormula = true;
        try {
            formulaTarget = active;
            if (active == null) {
                originalInput = "";
                addressLabel.setText(" ");
                addressLabel.setToolTipText(null);
                selectionInfo.setText(" ");
                selectionInfo.setToolTipText(null);
                formulaArea.setText("");
                formulaArea.setToolTipText(null);
                formulaArea.setEditable(false);
                return;
            }
            CellValue value = service.readCell(active.sheetIndex(), active.row(), active.column());
            String sheetName = service.sheetName(active.sheetIndex());
            String cellAddress = SheetTableModel.columnName(active.column()) + (active.row() + 1);
            addressLabel.setText(cellAddress);
            addressLabel.setToolTipText(sheetName + "!" + cellAddress);
            String format = value.numberFormat().isBlank() ? "" : " · 格式 " + value.numberFormat();
            String display = value.displayText();
            String metadata = typeName(value.kind()) + format + " · 显示值：" + oneLine(display);
            selectionInfo.setText(metadata);
            selectionInfo.setToolTipText(CellPreview.tooltip(typeName(value.kind()) + format + " · 显示值：" + display));
            originalInput = value.editText();
            formulaArea.setText(originalInput);
            formulaArea.setCaretPosition(0);
            formulaArea.setEditable(!readOnly && !loading && !disposed);
            formulaArea.setToolTipText(CellPreview.tooltip(value.kind() == CellValue.Kind.FORMULA
                    ? "公式：" + value.editText() + "\n显示值：" + display
                    : value.editText()));
        } finally {
            updatingFormula = false;
            queueFormulaHeightUpdate();
        }
    }

    private static String typeName(CellValue.Kind kind) {
        return switch (kind) {
            case EMPTY -> "空值";
            case TEXT -> "文本";
            case NUMBER -> "数字";
            case BOOLEAN -> "布尔";
            case DATE -> "日期";
            case FORMULA -> "公式";
            case ERROR -> "错误";
        };
    }

    private record ActiveCell(int sheetIndex, int row, int column) { }

    private ActiveCell activeCell() {
        int tabIndex = tabs.getSelectedIndex();
        if (tabIndex < 0 || tabIndex >= sheetTabs.size()) return null;
        SheetTab tab = sheetTabs.get(tabIndex);
        int row = tab.table.getSelectedRow();
        int column = tab.table.getSelectedColumn();
        if (row < 0 || column < 0) return null;
        if (row >= tab.model.getRowCount() || column >= tab.model.getColumnCount()) return null;
        return new ActiveCell(tab.sheetIndex, row, column);
    }

    private void commitFormulaBar() {
        commitFormulaBarSilently();
    }

    private void revertFormulaBar() {
        discardDraft();
        updateFormulaBarFromSelection();
        syncModifiedState();
        setStatus("已取消输入");
    }

    private void discardDraft() {
        draftChanged = false;
        updateNotice();
    }

    private boolean flushDraft() {
        if (!draftChanged) return true;
        if (isEditingBlocked() || formulaTarget == null) return false;
        ActiveCell target = formulaTarget;
        String input = formulaArea.getText();
        if (!commitCellDirect(target.sheetIndex(), target.row(), target.column(), input, false)) {
            if (!service.readCell(target.sheetIndex(), target.row(), target.column()).editText().equals(input)) {
                notice.setText("输入无效，已保留原值。请修正公式栏内容或按 Esc 取消。");
                notice.setVisible(true);
                SwingUtilities.invokeLater(() -> {
                    if (!disposed && draftChanged && target.equals(formulaTarget)) {
                        selectCell(target);
                        formulaArea.requestFocusInWindow();
                    }
                });
                return false;
            }
        }
        discardDraft();
        syncModifiedState();
        SheetTab tab = findTab(target.sheetIndex());
        tab.model.refreshCell(target.row(), target.column());
        tab.table.repaint();
        setStatus("已编辑");
        return true;
    }

    private void commitFormulaBarSilently() {
        if (draftChanged && flushDraft()) updateFormulaBarFromSelection();
    }

    private boolean finishEditing() {
        if (!flushDraft()) return false;
        for (var tab : sheetTabs) {
            if (tab.table.isEditing() && !tab.table.getCellEditor().stopCellEditing()) return false;
        }
        updateFormulaBarFromSelection();
        return true;
    }

    private void queueFormulaHeightUpdate() {
        if (heightUpdateQueued || disposed) return;
        heightUpdateQueued = true;
        SwingUtilities.invokeLater(() -> {
            heightUpdateQueued = false;
            if (disposed) return;
            int next = calculateFormulaHeight();
            if (next == formulaHeight) return;
            formulaHeight = next;
            updateFormulaScrollPolicy();
            formulaPanel.revalidate();
            formulaPanel.repaint();
            root.revalidate();
        });
    }

    private int calculateFormulaHeight() {
        if (formulaArea.getText().length() < 16) return FORMULA_MIN_HEIGHT;
        Insets insets = formulaArea.getInsets();
        FontMetrics metrics = formulaArea.getFontMetrics(formulaArea.getFont());
        int lineHeight = metrics.getHeight();
        int availableWidth = formulaScroll.getViewport().getExtentSize().width;
        if (availableWidth <= 16) availableWidth = Math.max(120, formulaScroll.getWidth() - 4);
        availableWidth = Math.max(24, availableWidth - insets.left - insets.right - 4);
        int textHeight = 0;
        int start = 0;
        String text = formulaArea.getText();
        for (int i = 0; i <= text.length(); i++) {
            if (i < text.length() && text.charAt(i) != '\n' && text.charAt(i) != '\r') continue;
            String paragraph = text.substring(start, i);
            int lineCount = 1;
            int currentWidth = 0;
            int index = 0;
            while (index < paragraph.length()) {
                int cp = paragraph.codePointAt(index);
                int next = index + Character.charCount(cp);
                int width = metrics.stringWidth(new String(Character.toChars(cp)));
                if (currentWidth > 0 && currentWidth + width > availableWidth) {
                    lineCount++;
                    currentWidth = width;
                } else {
                    currentWidth += width;
                }
                index = next;
            }
            textHeight += lineCount * lineHeight;
            if (i < text.length() && text.charAt(i) == '\r' && i + 1 < text.length()
                    && text.charAt(i + 1) == '\n') i++;
            start = i + 1;
        }
        int borderAndPanel = 12;
        int desired = textHeight + insets.top + insets.bottom + borderAndPanel;
        return Math.max(FORMULA_MIN_HEIGHT, Math.min(FORMULA_MAX_HEIGHT, desired));
    }

    private void updateFormulaScrollPolicy() {
        formulaScroll.setPreferredSize(new Dimension(120, formulaHeight));
        formulaScroll.setMinimumSize(new Dimension(120, formulaHeight));
        formulaScroll.setMaximumSize(new Dimension(Integer.MAX_VALUE, FORMULA_MAX_HEIGHT));
        boolean needsScroll = formulaHeight >= FORMULA_SCROLL_THRESHOLD;
        formulaScroll.setVerticalScrollBarPolicy(needsScroll
                ? ScrollPaneConstants.VERTICAL_SCROLLBAR_AS_NEEDED
                : ScrollPaneConstants.VERTICAL_SCROLLBAR_NEVER);
        formulaScroll.setHorizontalScrollBarPolicy(ScrollPaneConstants.HORIZONTAL_SCROLLBAR_AS_NEEDED);
    }

    int formulaHeightForTest() { return formulaHeight; }
    int formulaMaximumHeightForTest() { return FORMULA_MAX_HEIGHT; }
    JScrollPane formulaScrollForTest() { return formulaScroll; }

    private void setFullscreen(boolean enter) {
        if (disposed || switchingWindow || fullscreen.isFullscreen() == enter
                || (enter && (loading || service == null || openError != null))) return;
        switchingWindow = true;
        try {
            if (!loading && !finishWindowEdit()) {
                if (owner != null) owner.toFront();
                return;
            }
            List<ViewState> views = captureViews();
            if (enter) {
                fullscreen.enter();
            } else {
                fullscreen.exit();
                if (!host.isShowing()) selectEditorTab.run();
            }
            restoreWindowView(views);
        } catch (RuntimeException ex) {
            setStatus("全屏切换失败，" + safeMessage(ex));
        } finally {
            switchingWindow = false;
            updateFullscreenButton();
        }
    }

    private boolean finishWindowEdit() {
        // Default table editor may stop even when the formula is invalid; preserve the cell editor state.
        for (SheetTab tab : sheetTabs) {
            MergedCellTable table = tab.table;
            if (!table.isEditing()) continue;
            if (!flushDraft()) return false;
            int row = table.getEditingRow();
            int column = table.getEditingColumn();
            String input = table.getCellEditor().getCellEditorValue().toString();
            if (!tab.model.cell(row, column).editText().equals(input)) {
                if (!commitCellDirect(tab.sheetIndex, row, column, input, false)) {
                    setStatus("输入无效，请修正单元格内容或按 Esc 取消");
                    table.getEditorComponent().requestFocusInWindow();
                    return false;
                }
                tab.model.refreshCell(row, column);
            }
            table.getCellEditor().cancelCellEditing();
        }
        return finishEditing();
    }

    private void restoreWindowView(List<ViewState> views) {
        Container destination = root.getParent();
        Window window = SwingUtilities.getWindowAncestor(root);
        if (window != null && root.isShowing()) window.toFront();
        // 等新窗口布局完成再恢复像素位置。表格实例和多选模型均未更换。
        SwingUtilities.invokeLater(() -> {
            if (disposed || root.getParent() != destination) return;
            for (ViewState state : views) {
                SheetTab tab = findTab(state.sheetIndex());
                if (tab == null || state.paneWidth() <= 0 || state.paneHeight() <= 0) continue;
                ViewAnchorRestorer.restoreNow(tab.scrollPane.getViewport(), tab.table,
                        state.topRow(), state.leftColumn(), state.leftColumnOffset(), state.topRowOffset());
            }
            int index = tabs.getSelectedIndex();
            if (index >= 0 && index < sheetTabs.size() && root.isShowing()) {
                sheetTabs.get(index).table.requestFocusInWindow();
            }
        });
    }

    private void updateFullscreenButton() {
        boolean active = fullscreen.isFullscreen();
        fullscreenButton.setToolTipText(active ? "退出全屏（Esc）" : "在当前显示器全屏显示工作簿");
        fullscreenButton.setEnabled(!disposed && (active || (service != null && openError == null && !loading)));
    }

    private void selectCell(ActiveCell cell) {
        if (cell == null || sheetTabs.isEmpty()) return;
        int sheet = Math.min(cell.sheetIndex(), sheetTabs.size() - 1);
        tabs.setSelectedIndex(sheet);
        MergedCellTable table = sheetTabs.get(sheet).table;
        int row = Math.min(cell.row(), service.maxRows() - 1);
        int col = Math.min(cell.column(), service.maxColumns() - 1);
        table.ensureVisibleCell(row, col);
        table.changeSelection(row, col, false, false);
        table.scrollRectToVisible(table.getCellRect(row, col, true));
    }

    private ViewState viewState(SheetTab tab) {
        Point position = tab.scrollPane.getViewport().getViewPosition();
        int topRow = Math.max(0, tab.table.rowAtPoint(new Point(position.x + 1, position.y)));
        int leftColumn = Math.max(0, tab.table.columnAtPoint(new Point(position.x, position.y + 1)));
        int rowOffset = position.y - tab.table.getCellRect(topRow, 0, true).y;
        int columnOffset = position.x - tab.table.getCellRect(0, leftColumn, true).x;
        return new ViewState(tab.sheetIndex, tab.table.getSelectedRow(), tab.table.getSelectedColumn(),
                topRow, rowOffset, leftColumn, columnOffset,
                tab.horizontalScrollBar.getValue(), tab.verticalScrollBar.getValue(),
                tab.scrollPane.getViewport().getExtentSize().width,
                tab.scrollPane.getViewport().getExtentSize().height,
                tab.table.axisSelection());
    }

    private void restoreView(ViewState state, boolean rows, int index, int count, boolean insert,
                             boolean compensate) {
        if (state == null || state.sheetIndex() < 0 || state.sheetIndex() >= sheetTabs.size()) return;
        boolean adjustSelection = compensate && state.sheetIndex() == tabs.getSelectedIndex();
        SheetTab tab = sheetTabs.get(state.sheetIndex());
        int row = state.selectedRow();
        int column = state.selectedColumn();
        int topRow = state.topRow();
        int leftColumn = state.leftColumn();
        int end = index + count;
        if (adjustSelection && insert) {
            if (rows) {
                if (row >= index) row += count;
                if (topRow >= index) topRow += count;
            } else {
                if (column >= index) column += count;
                if (leftColumn >= index) leftColumn += count;
            }
        } else if (adjustSelection) {
            if (rows) {
                row = transformSelectedIndex(row, index, count);
                if (topRow >= index && topRow < end) {
                    topRow = index;
                    state = new ViewState(state.sheetIndex(), state.selectedRow(), state.selectedColumn(),
                            topRow, 0, state.leftColumn(), state.leftColumnOffset(),
                            state.horizontalPosition(), state.verticalPosition(),
                            state.paneWidth(), state.paneHeight(), state.axisSelection());
                } else if (topRow >= end) topRow -= count;
            } else {
                column = transformSelectedIndex(column, index, count);
                if (leftColumn >= index && leftColumn < end) leftColumn = index;
                else if (leftColumn >= end) leftColumn -= count;
            }
        }
        int limitRow = Math.max(0, tab.model.getRowCount() - 1);
        int limitColumn = Math.max(0, tab.model.getColumnCount() - 1);
        row = Math.max(0, Math.min(row, limitRow));
        column = Math.max(0, Math.min(column, limitColumn));
        topRow = Math.max(0, Math.min(topRow, limitRow));
        leftColumn = Math.max(0, Math.min(leftColumn, limitColumn));
        if (state.axisSelection() != null) {
            MergedCellTable.AxisSelection axis = state.axisSelection();
            int anchor = axis.anchor();
            int lead = axis.lead();
            boolean axisAffected = axis.rows() == rows;
            if (adjustSelection && axisAffected) {
                if (insert) {
                    if (anchor >= index) anchor += count;
                    if (lead >= index) lead += count;
                } else {
                    anchor = transformSelectedIndex(anchor, index, count);
                    lead = transformSelectedIndex(lead, index, count);
                }
            }
            tab.table.selectAxis(axis.rows(), Math.max(0, anchor), Math.max(0, lead));
        } else {
            tab.table.changeSelection(row, column, false, false);
        }
        Rectangle cell = tab.table.getCellRect(topRow, leftColumn, true);
        int x = ViewAnchorMath.viewOrigin(cell.x, -state.leftColumnOffset());
        int y = ViewAnchorMath.viewOrigin(cell.y, -state.topRowOffset());
        int maxX = Math.max(0, tab.table.getWidth() - tab.scrollPane.getViewport().getExtentSize().width);
        int maxY = Math.max(0, tab.table.getHeight() - tab.scrollPane.getViewport().getExtentSize().height);
        x = Math.min(x, maxX);
        y = Math.min(y, maxY);
        tab.scrollPane.getViewport().setViewPosition(new Point(x, y));
        // 新首屏锚点已按插删量换算，滚到该锚点并恢复其原始像素偏移即可，不再二次累加。
        tab.horizontalScrollBar.setValue(Math.min(x, tab.horizontalScrollBar.getMaximum()));
        tab.verticalScrollBar.setValue(Math.min(y, tab.verticalScrollBar.getMaximum()));
        tab.table.getTableHeader().repaint();
        tab.rowHeader.repaint();
        updateFormulaBarFromSelection();
    }

    private static int transformSelectedIndex(int value, int index, int count) {
        int end = index + count;
        if (value < index) return value;
        return value >= end ? value - count : index;
    }

    private List<ViewState> captureViews() {
        List<ViewState> states = new ArrayList<>();
        for (SheetTab tab : sheetTabs) states.add(viewState(tab));
        return states;
    }

    private ViewState findView(List<ViewState> states, int sheet) {
        return states.stream().filter(state -> state.sheetIndex() == sheet).findFirst().orElse(null);
    }

    private void restoreViews(List<ViewState> states, int sheet, boolean rows, int index, int count,
                              boolean insert, boolean compensate) {
        for (ViewState state : states) {
            SheetTab target = findTab(state.sheetIndex());
            if (target == null) continue;
            boolean transform = state.sheetIndex() == sheet;
            ViewState desired = state;
            if (transform && compensate) {
                int row = state.selectedRow();
                int column = state.selectedColumn();
                int firstRow = state.topRow();
                int firstColumn = state.leftColumn();
                MergedCellTable.AxisSelection axis = state.axisSelection();
                if (rows) {
                    row = insert ? ViewAnchorMath.afterInsert(row, index, count)
                            : ViewAnchorMath.afterDelete(row, index, count);
                    firstRow = insert ? ViewAnchorMath.afterInsert(firstRow, index, count)
                            : ViewAnchorMath.afterDelete(firstRow, index, count);
                } else {
                    column = insert ? ViewAnchorMath.afterInsert(column, index, count)
                            : ViewAnchorMath.afterDelete(column, index, count);
                    firstColumn = insert ? ViewAnchorMath.afterInsert(firstColumn, index, count)
                            : ViewAnchorMath.afterDelete(firstColumn, index, count);
                }
                if (axis != null && axis.rows() == rows) {
                    int anchor = insert ? (axis.anchor() >= index ? axis.anchor() + count : axis.anchor())
                            : transformSelectedIndex(axis.anchor(), index, count);
                    int lead = insert ? (axis.lead() >= index ? axis.lead() + count : axis.lead())
                            : transformSelectedIndex(axis.lead(), index, count);
                    axis = new MergedCellTable.AxisSelection(rows, anchor, lead);
                }
                desired = new ViewState(state.sheetIndex(), row, column, firstRow, state.topRowOffset(),
                        firstColumn, state.leftColumnOffset(), state.horizontalPosition(),
                        state.verticalPosition(), state.paneWidth(), state.paneHeight(), axis);
            }
            int row = Math.max(0, Math.min(desired.topRow(), target.model.getRowCount() - 1));
            int column = Math.max(0, Math.min(desired.leftColumn(), target.model.getColumnCount() - 1));
            target.table.ensureVisibleCell(row, column);
            ViewState restore = desired;
            if (transform) {
                ViewAnchorRestorer.restoreNow(target.scrollPane.getViewport(), target.table,
                        desired.topRow(), desired.leftColumn(), desired.leftColumnOffset(), desired.topRowOffset());
                javax.swing.SwingUtilities.invokeLater(() -> restoreSelection(restore));
            } else {
                target.scrollPane.getViewport().setViewPosition(
                        new Point(state.horizontalPosition(), state.verticalPosition()));
            }
        }
    }

    private void restoreSelection(ViewState state) {
        SheetTab tab = findTab(state.sheetIndex());
        if (tab == null) return;
        int row = Math.max(0, Math.min(state.selectedRow(), tab.model.getRowCount() - 1));
        int column = Math.max(0, Math.min(state.selectedColumn(), tab.model.getColumnCount() - 1));
        if (state.axisSelection() == null) tab.table.changeSelection(row, column, false, false);
        else tab.table.selectAxis(state.axisSelection().rows(), state.axisSelection().anchor(),
                state.axisSelection().lead());
    }

    private void selectSheet(int sheetIndex) {
        if (service == null || loading || disposed || openError != null) return;
        if (sheetIndex < 0 || sheetIndex >= tabs.getTabCount()) return;
        if (tabs.getSelectedIndex() == sheetIndex) {
            SheetTab tab = sheetTabs.get(sheetIndex);
            tab.table.requestFocusInWindow();
            return;
        }
        if (!finishEditing()) {
            sheetBar.setSelectedIndex(tabs.getSelectedIndex());
            return;
        }
        tabs.setSelectedIndex(sheetIndex);
        sheetBar.setSelectedIndex(sheetIndex);
        SheetTab tab = sheetTabs.get(sheetIndex);
        if (tab != null) tab.table.requestFocusInWindow();
        updateFormulaBarFromSelection();
        updateWrapButtonState();
    }

    private void addSheet() {
        if (isEditingBlocked() || service == null) return;
        if (!finishEditing()) return;
        int previousSelected = tabs.getSelectedIndex();
        List<ViewState> beforeViews = captureViews();
        EditHistory.Change underlying;
        try {
            underlying = service.createSheet();
        } catch (IOException | RuntimeException ex) {
            showEditError(safeMessage(ex));
            return;
        }
        int newIndex = service.sheetCount() - 1;
        rebuildTabs(newIndex);
        restoreSheetViews(beforeViews, newIndex);
        List<ViewState> afterViews = captureViews();
        history.push(new EditHistory.Change() {
            @Override public void undo() {
                underlying.undo();
                rebuildTabs(previousSelected);
                restoreSheetViews(beforeViews, previousSelected);
            }

            @Override public void redo() {
                underlying.redo();
                rebuildTabs(newIndex);
                restoreSheetViews(afterViews, newIndex);
            }
        });
        syncModifiedState();
        setStatus("已新建工作表“" + service.sheetName(newIndex) + "”");
    }

    private void deleteSheet(int sheetIndex) {
        if (isEditingBlocked() || service == null) return;
        if (sheetIndex < 0 || sheetIndex >= service.sheetCount()) return;
        if (!finishEditing()) return;
        String name = service.sheetName(sheetIndex);
        if (root.isShowing()) {
            int choice = JOptionPane.showConfirmDialog(root,
                    "确定删除工作表“" + name + "”吗？\n删除后可通过 Ctrl+Z 撤销。",
                    "删除工作表", JOptionPane.YES_NO_OPTION, JOptionPane.WARNING_MESSAGE);
            if (choice != JOptionPane.YES_OPTION) return;
        }
        int selectedBefore = tabs.getSelectedIndex();
        List<ViewState> beforeViews = captureViews();
        EditHistory.Change underlying;
        try {
            underlying = service.deleteSheet(sheetIndex);
        } catch (IOException | RuntimeException ex) {
            showEditError(safeMessage(ex));
            return;
        }
        int afterCount = service.sheetCount();
        int afterSelected = selectedBefore == sheetIndex
                ? Math.min(sheetIndex, afterCount - 1)
                : (selectedBefore > sheetIndex ? selectedBefore - 1 : selectedBefore);
        List<ViewState> remaining = remapViews(beforeViews, sheetIndex);
        rebuildTabs(afterSelected);
        restoreSheetViews(remaining, afterSelected);
        List<ViewState> afterViews = captureViews();
        history.push(new EditHistory.Change() {
            @Override public void undo() {
                underlying.undo();
                rebuildTabs(selectedBefore);
                restoreSheetViews(beforeViews, selectedBefore);
            }

            @Override public void redo() {
                underlying.redo();
                rebuildTabs(afterSelected);
                restoreSheetViews(afterViews, afterSelected);
            }
        });
        syncModifiedState();
        setStatus("已删除工作表“" + name + "”");
    }

    private List<ViewState> remapViews(List<ViewState> states, int removedIndex) {
        List<ViewState> result = new ArrayList<>();
        for (ViewState state : states) {
            if (state.sheetIndex() == removedIndex) continue;
            int mapped = state.sheetIndex() > removedIndex ? state.sheetIndex() - 1 : state.sheetIndex();
            result.add(new ViewState(mapped, state.selectedRow(), state.selectedColumn(),
                    state.topRow(), state.topRowOffset(), state.leftColumn(), state.leftColumnOffset(),
                    state.horizontalPosition(), state.verticalPosition(),
                    state.paneWidth(), state.paneHeight(), state.axisSelection()));
        }
        return result;
    }

    private void restoreSheetViews(List<ViewState> states, int selected) {
        if (service == null || tabs.getTabCount() == 0) return;
        int targetIndex = Math.max(0, Math.min(selected, tabs.getTabCount() - 1));
        if (tabs.getSelectedIndex() != targetIndex) tabs.setSelectedIndex(targetIndex);
        for (ViewState state : states) {
            if (findTab(state.sheetIndex()) == null) continue;
            restoreView(state, false, 0, 0, false, false);
        }
        sheetBar.setSelectedIndex(targetIndex);
    }

    private void changeStructure(int sheet, boolean rows, int index, int count, boolean insert) {
        if (isEditingBlocked() || count < 1) return;
        List<ViewState> viewsBefore = captureViews();
        if (!finishEditing()) return;
        SheetTab active = sheetTabs.get(Math.max(0, tabs.getSelectedIndex()));
        int selectedCount = rows ? active.table.getSelectedRowCount() : active.table.getSelectedColumnCount();
        EditHistory.Change change;
        try {
            change = service.changeStructure(sheet, rows, index, count, insert);
        } catch (IOException | RuntimeException ex) {
            showEditError(safeMessage(ex));
            return;
        }
        rebuildTabs();
        restoreViews(viewsBefore, sheet, rows, index, count, insert, true);
        ViewState afterView = viewState(sheetTabs.get(Math.max(0, tabs.getSelectedIndex())));
        ViewState finalAfterView = afterView;
        history.push(new EditHistory.Change() {
            @Override public void undo() {
                change.undo();
                rebuildTabs();
                restoreViews(viewsBefore, sheet, rows, index, count, insert, true);
            }
            @Override public void redo() {
                change.redo();
                rebuildTabs();
                restoreViews(List.of(finalAfterView), sheet, rows, index, count, insert, true);
            }
        });
        syncModifiedState();
        setStatus((insert ? "已插入" : "已删除") + count + (rows ? " 行" : " 列")
                + "（选中 " + selectedCount + "）可按 Ctrl+Z 撤销");
    }

    private void commitRowHeightChange(SheetTab tab, int row, int oldHeightPx, int newHeightPx) {
        if (tab == null || oldHeightPx == newHeightPx) return;
        if (isEditingBlocked()) {
            updateFormulaBarFromSelection();
            return;
        }
        service.setRowHeightPx(tab.sheetIndex, row, newHeightPx);
        history.push(new RowHeightChange(tab, row, oldHeightPx, newHeightPx));
        tab.rowHeader.revalidate();
        tab.rowHeader.repaint();
        syncModifiedState();
    }

    private void installHeaderMouse(MergedCellTable table, SheetTab tab) {
        JTableHeader header = table.getTableHeader();
        header.addMouseListener(new MouseAdapter() {
            private int[] before;

            @Override public void mousePressed(MouseEvent e) {
                before = new int[table.getColumnCount()];
                for (int c = 0; c < before.length; c++) {
                    before[c] = table.getColumnModel().getColumn(c).getWidth();
                }
            }

            @Override public void mouseReleased(MouseEvent e) {
                if (before == null) return;
                if (!isEditingBlocked() && service != null) {
                    List<EditHistory.Change> changes = new ArrayList<>();
                    for (int c = 0; c < Math.min(before.length, table.getColumnCount()); c++) {
                        int after = table.getColumnModel().getColumn(c).getWidth();
                        if (after != before[c]) {
                            service.setColumnWidthPx(tab.sheetIndex, c, after);
                            changes.add(new ColumnWidthChange(tab, c, before[c], after));
                        }
                    }
                    if (!changes.isEmpty()) {
                        history.push(changes.size() == 1 ? changes.get(0) : new CompoundChange(changes));
                        syncModifiedState();
                    }
                }
                before = null;
            }

            @Override public void mouseClicked(MouseEvent e) {
                if (e.getClickCount() != 2 || isEditingBlocked()) return;
                int column = header.columnAtPoint(e.getPoint());
                if (column < 0) return;
                Rectangle rect = header.getHeaderRect(column);
                if (Math.abs(e.getX() - (rect.x + rect.width)) <= 6) {
                    autoFitColumn(tab, column);
                }
            }
        });
    }

    private void autoFitColumn(SheetTab tab, int column) {
        if (tab == null || isEditingBlocked()) return;
        int oldWidth = service.columnWidthPx(tab.sheetIndex, column);
        if (oldWidth <= 0) return;
        int newWidth = requiredColumnWidth(tab, column);
        if (newWidth == oldWidth) return;
        service.setColumnWidthPx(tab.sheetIndex, column, newWidth);
        applyColumnWidth(tab, column, newWidth);
        history.push(new ColumnWidthChange(tab, column, oldWidth, newWidth));
        syncModifiedState();
    }

    private void autoFitAllColumns() {
        if (service == null || isEditingBlocked()) return;
        // Commit any pending formula-bar edit before measuring.
        if (!finishEditing()) return;
        List<EditHistory.Change> changes = new ArrayList<>();
        for (SheetTab tab : sheetTabs) {
            for (int c = 0; c < service.usedColumns(tab.sheetIndex); c++) {
                int oldWidth = service.columnWidthPx(tab.sheetIndex, c);
                if (oldWidth <= 0) continue;
                int newWidth = requiredColumnWidth(tab, c);
                if (newWidth != oldWidth) {
                    service.setColumnWidthPx(tab.sheetIndex, c, newWidth);
                    applyColumnWidth(tab, c, newWidth);
                    changes.add(new ColumnWidthChange(tab, c, oldWidth, newWidth));
                }
            }
        }
        if (!changes.isEmpty()) {
            history.push(changes.size() == 1 ? changes.get(0) : new CompoundChange(changes));
            syncModifiedState();
            setStatus("已自适应列宽");
        }
    }

    private int requiredColumnWidth(SheetTab tab, int column) {
        JTable table = tab.table;
        int max = Math.max(48, table.getTableHeader().getFontMetrics(
                table.getTableHeader().getFont()).stringWidth(tab.model.getColumnName(column)) + 24);
        for (int row = 0; row < service.usedRows(tab.sheetIndex); row++) {
            WorkbookService.MergedRange range = tab.model.mergedRangeAt(row, column);
            if (range != null && (range.columnSpan() > 1 || range.rowSpan() > 1)) continue;
            CellValue value = tab.model.cell(row, column);
            if (value.displayText().isEmpty()) continue;
            CellStyleData style = tab.model.styleAt(row, column);
            FontMetrics metrics = table.getFontMetrics(style.toFont(value.displayText()));
            int widestLine = 0;
            for (String line : value.displayText().split("\\R", -1)) {
                widestLine = Math.max(widestLine, metrics.stringWidth(line));
            }
            max = Math.max(max, widestLine + 14 + (style.bold() ? 4 : 0));
        }
        return Math.max(40, Math.min(1200, max));
    }

    private void applyColumnWidth(SheetTab tab, int column, int widthPx) {
        if (column < 0 || column >= tab.table.getColumnCount()) return;
        TableColumn tableColumn = tab.table.getColumnModel().getColumn(column);
        tableColumn.setPreferredWidth(widthPx);
        tableColumn.setWidth(widthPx);
        tab.table.revalidate();
        tab.table.repaint();
    }

    private void autoFitRow(SheetTab tab, int row) {
        if (tab == null || isEditingBlocked()) return;
        int oldHeight = tab.table.getRowHeight(row);
        int newHeight = requiredRowHeight(tab, row);
        if (newHeight == oldHeight) return;
        service.setRowHeightPx(tab.sheetIndex, row, newHeight);
        applyRowHeight(tab, row, newHeight);
        history.push(new RowHeightChange(tab, row, oldHeight, newHeight));
        syncModifiedState();
    }

    private void autoFitAllRows() {
        if (service == null || isEditingBlocked()) return;
        if (!finishEditing()) return;
        List<EditHistory.Change> changes = new ArrayList<>();
        for (SheetTab tab : sheetTabs) {
            for (int row = 0; row < service.usedRows(tab.sheetIndex); row++) {
                WorkbookService.MergedRange span = tab.model.mergedRangeAt(row, 0);
                if (span != null && span.rowSpan() > 1 && !span.isAnchor(row, 0)) continue;
                int oldHeight = tab.table.getRowHeight(row);
                int newHeight = requiredRowHeight(tab, row);
                if (newHeight != oldHeight) {
                    service.setRowHeightPx(tab.sheetIndex, row, newHeight);
                    applyRowHeight(tab, row, newHeight);
                    changes.add(new RowHeightChange(tab, row, oldHeight, newHeight));
                }
            }
        }
        if (!changes.isEmpty()) {
            history.push(changes.size() == 1 ? changes.get(0) : new CompoundChange(changes));
            syncModifiedState();
            setStatus("已自适应行高");
        }
    }

    private int requiredRowHeight(SheetTab tab, int row) {
        MergedCellTable table = tab.table;
        int max = 16;
        for (int column = 0; column < service.usedColumns(tab.sheetIndex); column++) {
            WorkbookService.MergedRange range = tab.model.mergedRangeAt(row, column);
            if (range != null && (range.rowSpan() > 1 || !range.isAnchor(row, column))) continue;
            CellValue value = tab.model.cell(row, column);
            if (value.displayText().isEmpty()) continue;
            CellStyleData style = tab.model.styleAt(row, column);
            if (!style.wrapText() && !value.displayText().contains("\n")) continue;
            int width = range != null && range.rowSpan() == 1
                    ? table.totalColumnWidth(range.firstColumn(), range.lastColumn())
                    : table.getColumnModel().getColumn(column).getWidth();
            FontMetrics metrics = table.getFontMetrics(style.toFont(value.displayText()));
            int charsWidth = Math.max(1, width - 8);
            int lines = countWrappedLines(value.displayText(), metrics, charsWidth);
            max = Math.max(max, lines * metrics.getHeight() + 6);
        }
        return Math.max(16, Math.min(600, max));
    }

    private static int countWrappedLines(String text, FontMetrics metrics, int maxWidth) {
        int total = 0;
        for (String paragraph : text.split("\\R", -1)) {
            if (paragraph.isEmpty()) {
                total++;
                continue;
            }
            int lines = 1;
            int start = 0;
            while (start < paragraph.length()) {
                int end = start + 1;
                while (end <= paragraph.length()
                        && metrics.stringWidth(paragraph.substring(start, end)) <= maxWidth) {
                    end++;
                }
                start = Math.max(start + 1, end - 1);
                if (start < paragraph.length()) lines++;
                else break;
            }
            total += lines;
        }
        return Math.max(1, total);
    }

    private void applyRowHeight(SheetTab tab, int row, int heightPx) {
        if (row < 0 || row >= tab.table.getRowCount()) return;
        tab.table.setRowHeight(row, Math.max(1, heightPx));
        tab.rowHeader.revalidate();
        tab.rowHeader.repaint();
        tab.table.revalidate();
        tab.table.repaint();
    }

    private void copySelection(MergedCellTable table) {
        int[] selectedRows = table.getSelectedRows();
        int[] selectedColumns = table.getSelectedColumns();
        if (selectedRows.length == 0 || selectedColumns.length == 0) return;
        java.util.Arrays.sort(selectedRows);
        java.util.Arrays.sort(selectedColumns);
        List<List<String>> grid = new ArrayList<>();
        SheetTableModel model = table.sheetModel();
        for (int row : selectedRows) {
            List<String> values = new ArrayList<>();
            for (int column : selectedColumns) {
                values.add(model.cell(row, column).editText());
            }
            grid.add(values);
        }
        String text = TsvCodec.encode(grid);
        java.awt.datatransfer.StringSelection selection =
                new java.awt.datatransfer.StringSelection(text);
        java.awt.Toolkit.getDefaultToolkit().getSystemClipboard().setContents(selection, null);
        setStatus("已复制 " + selectedRows.length + " 行 × " + selectedColumns.length + " 列");
    }

    private void pasteClipboard(MergedCellTable table, SheetTab tab) {
        if (isEditingBlocked() || !finishEditing()) return;
        java.awt.datatransfer.Transferable transferable =
                java.awt.Toolkit.getDefaultToolkit().getSystemClipboard().getContents(null);
        if (transferable == null || !transferable.isDataFlavorSupported(
                java.awt.datatransfer.DataFlavor.stringFlavor)) return;
        String clipboard;
        try {
            clipboard = (String) transferable.getTransferData(java.awt.datatransfer.DataFlavor.stringFlavor);
        } catch (Exception ex) {
            showEditError("无法读取剪贴板: " + safeMessage(ex));
            return;
        }
        List<List<String>> grid = TsvCodec.decode(clipboard);
        int startRow = table.getSelectedRow();
        int startColumn = table.getSelectedColumn();
        if (startRow < 0 || startColumn < 0) {
            startRow = 0;
            startColumn = 0;
        }
        int maxRows = service.maxRows();
        int maxColumns = service.maxColumns();
        if (startRow + grid.size() > maxRows
                || startColumn + maxColumnsFor(grid) > maxColumns) {
            showEditError("粘贴区域超出当前工作表范围，未执行粘贴。");
            return;
        }
        if (grid.isEmpty() || maxColumnsFor(grid) == 0) return;
        table.ensureVisibleCell(startRow + grid.size() - 1, startColumn + maxColumnsFor(grid) - 1);
        List<CellChange> cellChanges = new ArrayList<>();
        for (int r = 0; r < grid.size(); r++) {
            List<String> rowValues = grid.get(r);
            for (int c = 0; c < rowValues.size(); c++) {
                int targetRow = startRow + r;
                int targetColumn = startColumn + c;
                if (service.isCoveredByMerge(tab.sheetIndex, targetRow, targetColumn)) {
                    rollback(cellChanges);
                    showEditError("粘贴区域包含合并单元格的覆盖区域，未执行粘贴。");
                    return;
                }
                CellValue oldValue = service.readCell(tab.sheetIndex, targetRow, targetColumn);
                String input = rowValues.get(c);
                if (oldValue.editText().equals(input)) continue;
                try {
                    service.apply(tab.sheetIndex, targetRow, targetColumn, input);
                } catch (RuntimeException ex) {
                    rollback(cellChanges);
                    showEditError("粘贴失败: " + safeMessage(ex));
                    return;
                }
                CellValue newValue = service.readCell(tab.sheetIndex, targetRow, targetColumn);
                cellChanges.add(new CellChange(tab.sheetIndex, targetRow, targetColumn, oldValue, newValue));
            }
        }
        if (cellChanges.isEmpty()) return;
        history.push(cellChanges.size() == 1 ? cellChanges.get(0) : new CompoundChange(new ArrayList<>(cellChanges)));
        tab.model.refreshAll();
        tab.table.repaint();
        updateFormulaBarFromSelection();
        setStatus("已粘贴 " + grid.size() + " 行");
        syncModifiedState();
    }

    private void rollback(List<CellChange> changes) {
        for (int i = changes.size() - 1; i >= 0; i--) {
            CellChange change = changes.get(i);
            service.applySnapshot(change.sheetIndex, change.row, change.column, change.oldValue);
        }
    }

    private static int maxColumnsFor(List<List<String>> grid) {
        int max = 0;
        for (List<String> row : grid) max = Math.max(max, row.size());
        return max;
    }

    private void undo() {
        if (isEditingBlocked() || !finishEditing() || !history.canUndo()) return;
        history.undo();
        syncModifiedState();
        setStatus("已撤销");
    }

    private void redo() {
        if (isEditingBlocked() || !finishEditing() || !history.canRedo()) return;
        history.redo();
        syncModifiedState();
        setStatus("已重做");
    }

    private void saveAsync() {
        if (isEditingBlocked() || !finishEditing()) return;
        if (!history.isModified()) return;
        loading = true;
        setStatus("保存中…");
        updateActionState();
        new SwingWorker<Void, Void>() {
            @Override protected Void doInBackground() throws IOException {
                service.save();
                try { file.refresh(false, false); } catch (RuntimeException ignored) { }
                return null;
            }
            @Override protected void done() {
                if (disposed) return;
                loading = false;
                try {
                    get();
                    history.markSaved();
                    syncModifiedState();
                    setStatus("已保存");
                } catch (Exception ex) {
                    String message = safeMessage(ex.getCause() == null ? ex : ex.getCause());
                    updateActionState();
                    setStatus("保存失败（修改仍未保存）：" + message);
                    JOptionPane.showMessageDialog(root, message, "保存 Excel 失败", JOptionPane.ERROR_MESSAGE);
                }
            }
        }.execute();
    }

    private boolean hasLocalChanges() {
        return isModified() || sheetTabs.stream().anyMatch(tab -> tab.table.isEditing());
    }

    private void checkExternalChange() {
        if (service == null || disposed || loading || refreshing) return;
        refreshing = true;
        WorkbookService current = service;
        new SwingWorker<Boolean, Void>() {
            @Override protected Boolean doInBackground() throws IOException {
                return current.changedOnDisk();
            }
            @Override protected void done() {
                refreshing = false;
                if (disposed || loading || current != service) return;
                try {
                    if (!get()) {
                        if (externalConflict) {
                            externalConflict = false;
                            updateNotice();
                        }
                        return;
                    }
                    if (hasLocalChanges()) {
                        externalConflict = true;
                        updateNotice();
                    } else {
                        loadReplacement(true);
                    }
                } catch (Exception ex) {
                    setStatus("无法检查外部更改，已保留当前内容");
                }
            }
        }.execute();
    }

    private void reloadAsync() {
        if (service == null || loading || disposed) return;
        if (hasLocalChanges() && JOptionPane.showConfirmDialog(root,
                "未保存的修改将丢失，继续重新加载吗？", "重新加载",
                JOptionPane.YES_NO_OPTION) != JOptionPane.YES_OPTION) return;
        loadReplacement(false);
    }

    private void loadReplacement(boolean external) {
        loading = true;
        setStatus("重新加载中…");
        updateActionState();
        Path path = Path.of(file.getPath());
        new SwingWorker<WorkbookService, Void>() {
            @Override protected WorkbookService doInBackground() throws IOException {
                return WorkbookService.open(path);
            }
            @Override protected void done() {
                loading = false;
                WorkbookService next;
                try {
                    next = get();
                } catch (Exception ex) {
                    if (disposed) return;
                    updateActionState();
                    String reason = safeMessage(ex.getCause() == null ? ex : ex.getCause());
                    setStatus("重新加载失败，已保留当前内容。" + reason);
                    if (!external) JOptionPane.showMessageDialog(root, reason, "加载 Excel 失败", JOptionPane.ERROR_MESSAGE);
                    return;
                }
                if (disposed || (external && hasLocalChanges())) {
                    try { next.close(); } catch (IOException ignored) { }
                    if (!disposed) updateActionState();
                    return;
                }
                ActiveCell selected = activeCell();
                WorkbookService old = service;
                service = next;
                externalConflict = false;
                draftChanged = false;
                history.clear();
                refreshReadOnlyState();
                rebuildTabs();
                selectCell(selected);
                updateNotice();
                syncModifiedState();
                setStatus(external ? "已加载外部更改" : "已重新加载");
                try { old.close(); } catch (IOException ignored) { }
            }
        }.execute();
    }

    private void syncModifiedState() {
        boolean nowModified = isModified();
        if (nowModified != lastModifiedNotified) {
            lastModifiedNotified = nowModified;
            for (PropertyChangeListener listener : List.copyOf(listeners)) {
                listener.propertyChange(new PropertyChangeEvent(this, MODIFIED_PROPERTY,
                        !nowModified, nowModified));
            }
        }
        updateActionState();
    }

    private void updateActionState() {
        boolean ready = service != null && openError == null && !loading && !disposed;
        saveButton.setEnabled(ready && !readOnly && file.isWritable() && isModified());
        reloadButton.setEnabled(ready);
        undoButton.setEnabled(ready && (draftChanged || history.canUndo()));
        redoButton.setEnabled(ready && history.canRedo());
        boolean editable = ready && !readOnly;
        formulaArea.setEditable(editable && formulaTarget != null);
        for (SheetTab tab : sheetTabs) tab.model.setEditable(editable);
        tabs.setEnabled(!loading);
        sheetBar.setEditable(ready && !readOnly);
        updateWrapButtonState();
        updateFullscreenButton();
    }

    private void setStatus(String message) {
        String base = message == null ? "" : message;
        if (isModified()) {
            status.setText("● 未保存" + (base.isBlank() ? "" : " | " + base));
        } else {
            status.setText(base.isBlank() ? "就绪" : base);
        }
    }

    @Override public @NotNull JComponent getComponent() { return host; }
    @Override public @Nullable JComponent getPreferredFocusedComponent() {
        if (fullscreen.isFullscreen()) return null;
        if (!sheetTabs.isEmpty()) return sheetTabs.get(Math.max(0, tabs.getSelectedIndex())).table;
        return tabs;
    }
    @Override public @NotNull VirtualFile getFile() { return file; }
    @Override public <T> T getUserData(@NotNull Key<T> key) { return userData.getUserData(key); }
    @Override public <T> void putUserData(@NotNull Key<T> key, @Nullable T value) { userData.putUserData(key, value); }
    @Override public @NotNull String getName() { return file.getName(); }
    @Override public void setState(@NotNull FileEditorState state) {
        if (state instanceof EditorState editorState) {
            int tabIndex = Math.max(0, Math.min(editorState.tabIndex, tabs.getTabCount() - 1));
            if (tabIndex >= 0) tabs.setSelectedIndex(tabIndex);
            if (tabIndex >= 0 && tabIndex < sheetTabs.size()) {
                MergedCellTable table = sheetTabs.get(tabIndex).table;
                if (editorState.row >= 0 && editorState.row < table.getRowCount()
                        && editorState.column >= 0 && editorState.column < table.getColumnCount()) {
                    table.changeSelection(editorState.row, editorState.column, false, false);
                }
            }
        }
    }
    @Override public boolean isModified() { return service != null && openError == null && (draftChanged || history.isModified()); }
    @Override public boolean isValid() { return !disposed && file.isValid(); }
    @Override public void selectNotify() {
        updateFormulaBarFromSelection();
        checkExternalChange();
    }
    @Override public void deselectNotify() { }
    @Override public void addPropertyChangeListener(@NotNull PropertyChangeListener listener) { listeners.add(listener); }
    @Override public void removePropertyChangeListener(@NotNull PropertyChangeListener listener) { listeners.remove(listener); }
    @Override public void dispose() {
        if (disposed) return;
        disposed = true;
        if (owner != null) owner.removeWindowListener(activation);
        owner = null;
        fullscreen.dispose();
        if (service != null) {
            try { service.close(); } catch (IOException ignored) { }
        }
    }
    @Override public @NotNull FileEditorState getState(@NotNull FileEditorStateLevel level) {
        ActiveCell active = activeCell();
        return new EditorState(tabs.getSelectedIndex(),
                active == null ? -1 : active.row(),
                active == null ? -1 : active.column());
    }

    private final class CellChange implements EditHistory.Change {
        final int sheetIndex;
        final int row;
        final int column;
        final CellValue oldValue;
        final CellValue newValue;

        CellChange(int sheetIndex, int row, int column, CellValue oldValue, CellValue newValue) {
            this.sheetIndex = sheetIndex;
            this.row = row;
            this.column = column;
            this.oldValue = oldValue;
            this.newValue = newValue;
        }

        @Override public void undo() { applySnapshot(oldValue); }
        @Override public void redo() { applySnapshot(newValue); }

        private void applySnapshot(CellValue snapshot) {
            service.applySnapshot(sheetIndex, row, column, snapshot);
            SheetTab tab = findTab(sheetIndex);
            if (tab != null) {
                tab.model.refreshCell(row, column);
                tab.table.repaint();
            }
            updateFormulaBarFromSelection();
        }
    }

    private final class ColumnWidthChange implements EditHistory.Change {
        final int sheetIndex;
        final int column;
        final int oldWidthPx;
        final int newWidthPx;

        ColumnWidthChange(SheetTab tab, int column, int oldWidthPx, int newWidthPx) {
            this.sheetIndex = tab.sheetIndex;
            this.column = column;
            this.oldWidthPx = oldWidthPx;
            this.newWidthPx = newWidthPx;
        }

        @Override public void undo() { apply(oldWidthPx); }
        @Override public void redo() { apply(newWidthPx); }

        private void apply(int widthPx) {
            SheetTab tab = findTab(sheetIndex);
            service.setColumnWidthPx(sheetIndex, column, widthPx);
            applyColumnWidth(tab, column, widthPx);
            updateFormulaBarFromSelection();
        }
    }

    private final class RowHeightChange implements EditHistory.Change {
        final int sheetIndex;
        final int row;
        final int oldHeightPx;
        final int newHeightPx;

        RowHeightChange(SheetTab tab, int row, int oldHeightPx, int newHeightPx) {
            this.sheetIndex = tab.sheetIndex;
            this.row = row;
            this.oldHeightPx = oldHeightPx;
            this.newHeightPx = newHeightPx;
        }

        @Override public void undo() { apply(oldHeightPx); }
        @Override public void redo() { apply(newHeightPx); }

        private void apply(int heightPx) {
            SheetTab tab = findTab(sheetIndex);
            service.setRowHeightPx(sheetIndex, row, heightPx);
            applyRowHeight(tab, row, heightPx);
            updateFormulaBarFromSelection();
        }
    }

    private final class WrapTextChange implements EditHistory.Change {
        final int sheetIndex;
        final List<WorkbookService.CellWrapState> before;
        final List<WorkbookService.CellWrapState> after;

        WrapTextChange(int sheetIndex, List<WorkbookService.CellWrapState> before,
                       List<WorkbookService.CellWrapState> after) {
            this.sheetIndex = sheetIndex;
            this.before = List.copyOf(before);
            this.after = List.copyOf(after);
        }

        @Override public void undo() { apply(before); }
        @Override public void redo() { apply(after); }

        private void apply(List<WorkbookService.CellWrapState> states) {
            service.applyWrapTextStates(sheetIndex, states);
            SheetTab tab = findTab(sheetIndex);
            if (tab != null) {
                for (WorkbookService.CellWrapState state : states) {
                    tab.model.refreshCell(state.row(), state.column());
                }
                tab.table.repaint();
                tab.rowHeader.repaint();
            }
        }
    }

    private final class CompoundChange implements EditHistory.Change {
        final List<EditHistory.Change> changes;

        CompoundChange(List<EditHistory.Change> changes) {
            this.changes = List.copyOf(changes);
        }

        @Override public void undo() {
            for (int i = changes.size() - 1; i >= 0; i--) changes.get(i).undo();
            updateFormulaBarFromSelection();
        }

        @Override public void redo() {
            for (EditHistory.Change change : changes) change.redo();
            updateFormulaBarFromSelection();
        }
    }

    private record EditorState(int tabIndex, int row, int column) implements FileEditorState {
        @Override public boolean canBeMergedWith(@NotNull FileEditorState otherState,
                                                   @NotNull FileEditorStateLevel level) {
            return otherState instanceof EditorState other
                    && tabIndex == other.tabIndex && row == other.row && column == other.column;
        }
    }

    private static String oneLine(String text) {
        return text == null ? "" : text.replace("\r\n", " ↵ ").replace('\n', ' ')
                .replace('\r', ' ');
    }

    private static String escapeHtml(String text) {
        return text == null ? "" : text.replace("&", "&amp;")
                .replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>");
    }
}
