package com.csuftt.xlseditor;

import javax.swing.*;
import java.awt.*;
import java.awt.event.WindowAdapter;
import java.awt.event.WindowEvent;
import java.util.Objects;

/** 仅移动 Swing 工作区，文件和编辑状态仍由原 FileEditor 管理。所有操作在 EDT 上进行。 */
final class FullscreenController {
    interface Factory {
        Surface create(GraphicsConfiguration config, String title, Runnable requestExit);
    }

    interface Surface {
        Container container();
        void showWindow();
        void dispose();
    }

    private final JPanel host;
    private final JComponent content;
    private final String title;
    private final Runnable requestExit;
    private final Factory factory;
    private Surface surface;
    private JPanel placeholder;
    private boolean disposed;

    FullscreenController(JPanel host, JComponent content, String title, Runnable requestExit, Factory factory) {
        this.host = host;
        this.content = content;
        this.title = title;
        this.requestExit = requestExit;
        this.factory = factory;
    }

    static Factory defaultFactory() { return FrameSurface::new; }

    boolean isFullscreen() { return surface != null; }

    void enter() {
        if (disposed || isFullscreen()) return;
        JPanel waiting = new JPanel(new GridBagLayout());
        waiting.setBackground(XlsTheme.CHROME);
        // 旧窗口的延迟关闭事件不能关闭下一次打开的全屏窗口。
        Runnable close = () -> {
            if (!disposed && placeholder == waiting) requestExit.run();
        };
        Box box = Box.createVerticalBox();
        JLabel message = new JLabel("工作簿已在独立窗口中全屏显示");
        message.setFont(XlsTheme.UI_FONT);
        message.setForeground(XlsTheme.TEXT);
        message.setAlignmentX(Component.CENTER_ALIGNMENT);
        JButton back = new JButton("返回编辑器");
        XlsTheme.styleButton(back);
        back.setAlignmentX(Component.CENTER_ALIGNMENT);
        back.addActionListener(event -> close.run());
        box.add(message);
        box.add(Box.createVerticalStrut(12));
        box.add(back);
        waiting.add(box);

        surface = Objects.requireNonNull(factory.create(host.getGraphicsConfiguration(), title, close));
        placeholder = waiting;
        try {
            Container target = surface.container();
            if (target == null) throw new IllegalStateException("全屏窗口缺少内容容器");
            target.add(content, BorderLayout.CENTER);
            host.add(waiting, BorderLayout.CENTER);
            host.revalidate();
            host.repaint();
            surface.showWindow();
        } catch (RuntimeException | Error failure) {
            try {
                exit();
            } catch (RuntimeException | Error cleanup) {
                failure.addSuppressed(cleanup);
            }
            throw failure;
        }
    }

    void exit() {
        if (!isFullscreen()) return;
        Surface previous = surface;
        surface = null;
        JPanel waiting = placeholder;
        placeholder = null;
        try {
            host.remove(waiting);
            if (content.getParent() != host) host.add(content, BorderLayout.CENTER);
            host.revalidate();
            host.repaint();
        } finally {
            previous.dispose();
        }
    }

    void dispose() {
        disposed = true;
        exit();
    }

    private static final class FrameSurface implements Surface {
        private final JFrame frame;

        FrameSurface(GraphicsConfiguration config, String title, Runnable requestExit) {
            frame = new JFrame(title, config);
            frame.setUndecorated(true);
            frame.setDefaultCloseOperation(WindowConstants.DO_NOTHING_ON_CLOSE);
            frame.addWindowListener(new WindowAdapter() {
                @Override public void windowClosing(WindowEvent event) { requestExit.run(); }
            });
        }

        @Override public Container container() { return frame.getContentPane(); }

        @Override public void showWindow() {
            frame.setBounds(frame.getGraphicsConfiguration().getBounds());
            frame.setVisible(true);
        }

        @Override public void dispose() { frame.dispose(); }
    }
}
