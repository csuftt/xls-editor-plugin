package com.csuftt.xlseditor;

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import java.awt.*;
import java.awt.event.MouseAdapter;
import java.awt.event.MouseEvent;
import java.util.ArrayList;
import java.util.List;
import java.util.function.Consumer;
import java.util.function.IntConsumer;

/** 底部单行 Sheet 栏：超长名称省略，全部 Sheet 弹窗可跳转，并提供新建/删除入口。 */
final class SheetTabBar extends JPanel {
    private static final int MIN_TAB_WIDTH = 62;
    private static final int MAX_TAB_WIDTH = 178;
    private static final int TAB_GAP = 2;

    private final Consumer<Integer> onSelect;
    private final Runnable onCreate;
    private final IntConsumer onDelete;
    private final TabStrip strip = new TabStrip();
    private final JButton moreButton = new JButton("…");
    private final JButton addButton = new JButton("+");
    private final JPopupMenu chooser = new JPopupMenu();
    private final DefaultListModel<SheetEntry> choiceModel = new DefaultListModel<>();
    private final JList<SheetEntry> choiceList = new JList<>(choiceModel);
    private final JButton chooserNewButton = new JButton("新建工作表");
    private final JButton chooserDeleteButton = new JButton("删除当前工作表");

    private List<SheetEntry> entries = List.of();
    private int selectedIndex = -1;
    private boolean editable = true;

    SheetTabBar(Consumer<Integer> onSelect, Runnable onCreate, IntConsumer onDelete) {
        super(new BorderLayout(0, 0));
        this.onSelect = onSelect;
        this.onCreate = onCreate;
        this.onDelete = onDelete;
        setOpaque(true);
        setBackground(XlsTheme.CHROME);
        setBorder(BorderFactory.createCompoundBorder(
                new javax.swing.border.MatteBorder(1, 0, 0, 0, XlsTheme.BORDER),
                new EmptyBorder(2, 4, 2, 2)));

        moreButton.setToolTipText("查看全部工作表");
        moreButton.setPreferredSize(new Dimension(32, 25));
        addButton.setToolTipText("新建工作表");
        addButton.setPreferredSize(new Dimension(32, 25));
        XlsTheme.styleButton(moreButton);
        XlsTheme.styleButton(addButton);
        moreButton.addActionListener(e -> showChooser());
        addButton.addActionListener(e -> {
            if (editable) onCreate.run();
        });

        JPanel controls = new JPanel(new FlowLayout(FlowLayout.LEFT, 3, 0));
        controls.setOpaque(false);
        controls.add(moreButton);
        controls.add(addButton);
        add(strip, BorderLayout.CENTER);
        add(controls, BorderLayout.EAST);
        buildChooser();
    }

    void setSheets(List<WorkbookService.SheetInfo> sheets, int selectedSheetIndex, boolean editable) {
        List<SheetEntry> next = new ArrayList<>();
        for (WorkbookService.SheetInfo info : sheets) {
            next.add(new SheetEntry(info.index(), info.name(), info.hidden()));
        }
        this.entries = List.copyOf(next);
        this.selectedIndex = selectedSheetIndex;
        this.editable = editable;
        strip.rebuild();
        refreshChooser();
        updateControlState();
    }

    void clear() {
        entries = List.of();
        selectedIndex = -1;
        strip.rebuild();
        refreshChooser();
        updateControlState();
    }

    void setSelectedIndex(int sheetIndex) {
        if (selectedIndex == sheetIndex) return;
        selectedIndex = sheetIndex;
        strip.updateSelection();
        refreshChooserSelection();
    }

    void setEditable(boolean editable) {
        this.editable = editable;
        updateControlState();
    }

    private void updateControlState() {
        moreButton.setEnabled(!entries.isEmpty());
        addButton.setEnabled(editable && !entries.isEmpty());
        chooserNewButton.setEnabled(editable && !entries.isEmpty());
        chooserDeleteButton.setEnabled(editable && entries.size() > 1);
    }

    private void buildChooser() {
        chooser.setBorder(new LineBorder(XlsTheme.BORDER));
        chooser.setLayout(new BorderLayout());
        JPanel panel = new JPanel(new BorderLayout(0, 4));
        panel.setBackground(XlsTheme.SURFACE);
        panel.setBorder(new EmptyBorder(7, 7, 7, 7));
        JLabel title = new JLabel("全部工作表");
        title.setFont(XlsTheme.UI_BOLD);
        title.setForeground(XlsTheme.TEXT);
        panel.add(title, BorderLayout.NORTH);

        choiceList.setFont(XlsTheme.UI_FONT);
        choiceList.setForeground(XlsTheme.TEXT);
        choiceList.setBackground(XlsTheme.SURFACE);
        choiceList.setSelectionBackground(XlsTheme.ACCENT_SOFT);
        choiceList.setSelectionForeground(XlsTheme.TEXT);
        choiceList.setFixedCellHeight(28);
        choiceList.setVisibleRowCount(10);
        choiceList.setCellRenderer(new DefaultListCellRenderer() {
            @Override public Component getListCellRendererComponent(JList<?> list, Object value, int index,
                                                                    boolean selected, boolean focused) {
                JLabel label = (JLabel) super.getListCellRendererComponent(list, value, index, selected, focused);
                if (value instanceof SheetEntry entry) {
                    label.setText(entry.displayTitle());
                    label.setToolTipText(entry.displayTitle());
                }
                label.setFont(XlsTheme.UI_FONT);
                label.setForeground(XlsTheme.TEXT);
                label.setBackground(selected ? XlsTheme.ACCENT_SOFT : XlsTheme.SURFACE);
                label.setBorder(new EmptyBorder(0, 10, 0, 10));
                return label;
            }
        });
        choiceList.addMouseListener(new MouseAdapter() {
            @Override public void mouseClicked(MouseEvent event) {
                if (!SwingUtilities.isLeftMouseButton(event)) return;
                int index = choiceList.locationToIndex(event.getPoint());
                if (index < 0 || index >= choiceModel.size()) return;
                chooseEntry(choiceModel.getElementAt(index));
            }
        });
        JScrollPane scroll = new JScrollPane(choiceList);
        XlsTheme.styleScrollPane(scroll);
        scroll.setBorder(new LineBorder(XlsTheme.BORDER));
        scroll.setPreferredSize(new Dimension(270, 260));
        panel.add(scroll, BorderLayout.CENTER);

        XlsTheme.styleButton(chooserNewButton);
        XlsTheme.styleButton(chooserDeleteButton);
        chooserNewButton.addActionListener(e -> {
            chooser.setVisible(false);
            if (editable) onCreate.run();
        });
        chooserDeleteButton.addActionListener(e -> {
            chooser.setVisible(false);
            if (editable) onDelete.accept(selectedIndex);
        });
        JPanel actions = new JPanel(new GridLayout(1, 2, 5, 0));
        actions.setOpaque(false);
        actions.add(chooserNewButton);
        actions.add(chooserDeleteButton);
        panel.add(actions, BorderLayout.SOUTH);
        chooser.add(panel, BorderLayout.CENTER);
    }

    private void refreshChooser() {
        choiceModel.clear();
        for (SheetEntry entry : entries) choiceModel.addElement(entry);
        chooserDeleteButton.setEnabled(editable && entries.size() > 1);
        refreshChooserSelection();
    }

    private void refreshChooserSelection() {
        int position = -1;
        for (int i = 0; i < entries.size(); i++) {
            if (entries.get(i).index() == selectedIndex) {
                position = i;
                break;
            }
        }
        if (position >= 0) {
            choiceList.setSelectedIndex(position);
            choiceList.ensureIndexIsVisible(position);
        } else {
            choiceList.clearSelection();
        }
    }

    void showChooser() {
        if (entries.isEmpty()) return;
        refreshChooserSelection();
        chooser.show(moreButton, 0, -chooser.getPreferredSize().height);
    }

    JPopupMenu chooserForTest() {
        return chooser;
    }

    JList<?> chooserListForTest() {
        return choiceList;
    }

    List<String> chooserTitlesForTest() {
        return entries.stream().map(SheetEntry::displayTitle).toList();
    }

    void chooseForTest(int position) {
        if (position < 0 || position >= choiceModel.size()) return;
        chooseEntry(choiceModel.getElementAt(position));
    }

    private void chooseEntry(SheetEntry entry) {
        chooser.setVisible(false);
        onSelect.accept(entry.index());
    }

    private record SheetEntry(int index, String name, boolean hidden) {
        String displayTitle() {
            return hidden ? name + "（隐藏）" : name;
        }
    }

    private final class TabStrip extends JPanel {
        private final List<TabButton> buttons = new ArrayList<>();

        TabStrip() {
            setLayout(null);
            setOpaque(false);
        }

        void rebuild() {
            removeAll();
            buttons.clear();
            for (SheetEntry entry : entries) {
                TabButton button = new TabButton(entry);
                buttons.add(button);
                add(button);
            }
            revalidate();
            repaint();
        }

        void updateSelection() {
            for (int i = 0; i < buttons.size(); i++) {
                TabButton button = buttons.get(i);
                button.setSelected(entries.get(i).index() == selectedIndex);
            }
            revalidate();
            repaint();
        }

        @Override public void doLayout() {
            if (buttons.isEmpty()) return;
            int width = getWidth();
            int height = getHeight();
            if (width <= 0 || height <= 0) return;

            int count = buttons.size();
            int[] natural = new int[count];
            FontMetrics metrics = getFontMetrics(XlsTheme.UI_FONT);
            long naturalTotal = 0;
            for (int i = 0; i < count; i++) {
                String title = entries.get(i).displayTitle();
                natural[i] = Math.max(MIN_TAB_WIDTH, Math.min(MAX_TAB_WIDTH,
                        metrics.stringWidth(title) + 22));
                naturalTotal += natural[i];
            }
            naturalTotal += (long) TAB_GAP * Math.max(0, count - 1);
            int[] widths = new int[count];
            boolean[] visible = new boolean[count];
            if (naturalTotal <= width) {
                for (int i = 0; i < count; i++) {
                    visible[i] = true;
                    widths[i] = natural[i];
                }
            } else {
                long minimumTotal = (long) count * MIN_TAB_WIDTH + (long) TAB_GAP * (count - 1);
                if (minimumTotal <= width) {
                    int extra = (int) (width - minimumTotal);
                    int each = extra / count;
                    int remainder = extra % count;
                    for (int i = 0; i < count; i++) {
                        visible[i] = true;
                        widths[i] = MIN_TAB_WIDTH + each + (i < remainder ? 1 : 0);
                    }
                } else {
                    int visibleCount = Math.max(1, (width + TAB_GAP) / (MIN_TAB_WIDTH + TAB_GAP));
                    int selectedPosition = 0;
                    for (int i = 0; i < entries.size(); i++) {
                        if (entries.get(i).index() == selectedIndex) {
                            selectedPosition = i;
                            break;
                        }
                    }
                    int start = Math.max(0, selectedPosition - visibleCount / 2);
                    start = Math.min(start, Math.max(0, count - visibleCount));
                    for (int i = 0; i < count; i++) {
                        visible[i] = i >= start && i < start + visibleCount;
                        widths[i] = MIN_TAB_WIDTH;
                    }
                    int leftover = width - (visibleCount * MIN_TAB_WIDTH + TAB_GAP * (visibleCount - 1));
                    if (leftover > 0) {
                        int extra = leftover / visibleCount;
                        int remainder = leftover % visibleCount;
                        for (int i = 0; i < visibleCount; i++) {
                            widths[start + i] += extra + (i < remainder ? 1 : 0);
                        }
                    }
                }
            }
            int x = 0;
            for (int i = 0; i < count; i++) {
                TabButton button = buttons.get(i);
                button.setVisible(visible[i]);
                if (!visible[i]) continue;
                int w = Math.max(1, widths[i]);
                button.setBounds(x, 0, w, height);
                String text = ellipsize(entries.get(i).displayTitle(), metrics, Math.max(0, w - 20));
                button.setText(text);
                x += w + TAB_GAP;
            }
        }
    }

    private final class TabButton extends JToggleButton {
        private final SheetEntry entry;
        private final JPopupMenu context = new JPopupMenu();

        TabButton(SheetEntry entry) {
            super(entry.displayTitle());
            this.entry = entry;
            XlsTheme.styleButton(this);
            setSelected(entry.index() == selectedIndex);
            setToolTipText(entry.displayTitle());
            setFocusable(false);
            addActionListener(e -> onSelect.accept(entry.index()));
            JMenuItem delete = new JMenuItem("删除工作表");
            delete.setFont(XlsTheme.UI_FONT);
            delete.addActionListener(e -> {
                if (editable) onDelete.accept(entry.index());
            });
            context.setBorder(new LineBorder(XlsTheme.BORDER));
            context.add(delete);
            addMouseListener(new MouseAdapter() {
                @Override public void mousePressed(MouseEvent event) { maybeShow(event); }
                @Override public void mouseReleased(MouseEvent event) { maybeShow(event); }
                private void maybeShow(MouseEvent event) {
                    if (!event.isPopupTrigger()) return;
                    delete.setEnabled(editable && entries.size() > 1);
                    context.show(event.getComponent(), event.getX(), event.getY());
                }
            });
        }
    }

    private static String ellipsize(String text, FontMetrics metrics, int maxWidth) {
        if (text == null) return "";
        if (metrics.stringWidth(text) <= maxWidth) return text;
        String suffix = "...";
        if (maxWidth <= metrics.stringWidth(suffix)) return suffix;
        int low = 0;
        int high = text.length();
        while (low < high) {
            int mid = (low + high + 1) / 2;
            if (metrics.stringWidth(text.substring(0, mid) + suffix) <= maxWidth) low = mid;
            else high = mid - 1;
        }
        return text.substring(0, low) + suffix;
    }
}
