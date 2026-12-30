package com.csuftt.xlseditor;

import org.junit.jupiter.api.Test;

import javax.swing.JButton;
import javax.swing.JComponent;
import javax.swing.JPanel;
import javax.swing.SwingUtilities;
import java.awt.BorderLayout;
import java.awt.Color;
import java.awt.Component;
import java.awt.Container;
import java.awt.GraphicsConfiguration;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Deque;
import java.util.List;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicReference;

import static org.junit.jupiter.api.Assertions.*;

class FullscreenControllerTest {
    @Test
    void enterMovesContentToSurfaceAndExitRestoresSameComponentForRepeatedRounds() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            content.putClientProperty("marker", "workbook");
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx - 全屏", exitRequests::incrementAndGet, factory);

            controller.enter();

            assertTrue(controller.isFullscreen());
            assertEquals(1, factory.surfaces.size());
            FakeSurface first = factory.surfaces.get(0);
            assertEquals("工作簿.xlsx - 全屏", factory.titles.get(0));
            assertSame(first.container, content.getParent());
            assertEquals(1, first.showCount.get());
            assertFalse(SwingUtilities.isDescendingFrom(content, host));
            JButton back = findButton(host);
            assertNotNull(back);
            assertTrue(SwingUtilities.isDescendingFrom(back, host));
            assertEquals(1, host.getComponentCount());
            Component placeholder = host.getComponent(0);
            assertTrue(placeholder instanceof JPanel);
            assertTrue(brightness(((JPanel) placeholder).getBackground()) >= 200,
                    "placeholder must stay light");
            assertEquals(0, exitRequests.get());
            assertEquals(0, first.disposeCount.get());

            controller.enter();
            assertEquals(1, factory.surfaces.size());
            assertEquals(1, first.showCount.get());

            controller.exit();

            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertTrue(SwingUtilities.isDescendingFrom(content, host));
            assertNull(findButton(host));
            assertEquals(1, host.getComponentCount());
            assertSame(content, host.getComponent(0));
            assertEquals(1, first.disposeCount.get());
            assertEquals(0, exitRequests.get());

            controller.enter();
            assertTrue(controller.isFullscreen());
            assertEquals(2, factory.surfaces.size());
            FakeSurface second = factory.surfaces.get(1);
            assertSame(second.container, content.getParent());
            assertEquals(1, second.container.getComponentCount());
            assertSame(content, second.container.getComponent(0));
            assertEquals(1, second.showCount.get());
            assertEquals(0, second.disposeCount.get());

            controller.exit();
            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertEquals(1, second.disposeCount.get());
            assertEquals(0, exitRequests.get());
            controller.dispose();
            assertSame(host, content.getParent());
        });
    }

    @Test
    void placeholderButtonAndWindowCloseRequestExitWithoutClosingWindow() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            controller.enter();
            FakeSurface surface = factory.surfaces.get(0);
            JButton back = findButton(host);
            assertNotNull(back);

            back.doClick();
            assertEquals(1, exitRequests.get());
            assertTrue(controller.isFullscreen());
            assertEquals(0, surface.disposeCount.get());

            factory.closeRequests.get(0).run();
            assertEquals(2, exitRequests.get());
            assertTrue(controller.isFullscreen());
            assertEquals(0, surface.disposeCount.get());
            assertSame(surface.container, content.getParent());

            controller.exit();
            assertFalse(controller.isFullscreen());
            assertEquals(1, surface.disposeCount.get());
            assertEquals(2, exitRequests.get());
            controller.dispose();
        });
    }

    @Test
    void failedEnterRestoresHostAndDisposesSurface() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            IllegalStateException showFailure = new IllegalStateException("显示失败");
            FakeSurface failing = new FakeSurface();
            failing.showFailure = showFailure;
            factory.pending.add(failing);

            IllegalStateException thrown = assertThrows(IllegalStateException.class, controller::enter);
            assertSame(showFailure, thrown);
            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertNull(findButton(host));
            assertEquals(1, host.getComponentCount());
            assertSame(content, host.getComponent(0));
            assertEquals(1, failing.disposeCount.get());
            assertEquals(0, exitRequests.get());

            controller.enter();
            assertTrue(controller.isFullscreen());
            FakeSurface healthy = factory.surfaces.get(factory.surfaces.size() - 1);
            assertNotSame(failing, healthy);
            assertSame(healthy.container, content.getParent());
            assertNotNull(findButton(host));

            controller.exit();
            assertSame(host, content.getParent());
            assertNull(findButton(host));
            controller.dispose();
        });
    }

    @Test
    void failedSurfaceCreationLeavesHostUntouched() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            factory.createFailure = new IllegalStateException("创建失败");
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            IllegalStateException thrown = assertThrows(IllegalStateException.class, controller::enter);
            assertSame(factory.createFailure, thrown);
            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertNull(findButton(host));
            assertEquals(1, host.getComponentCount());
            assertEquals(0, factory.surfaces.size());
            assertEquals(0, exitRequests.get());

            factory.createFailure = null;
            controller.enter();
            assertTrue(controller.isFullscreen());
            assertSame(factory.surfaces.get(0).container, content.getParent());
            assertNotNull(findButton(host));
            controller.dispose();
            assertSame(host, content.getParent());
            assertEquals(0, exitRequests.get());
        });
    }

    @Test
    void surfaceWithoutContainerRollsBack() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FakeSurface broken = new FakeSurface();
            broken.returnNullContainer = true;
            factory.pending.add(broken);
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            assertThrows(IllegalStateException.class, controller::enter);
            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertNull(findButton(host));
            assertEquals(1, host.getComponentCount());
            assertEquals(1, broken.disposeCount.get());
            assertEquals(0, exitRequests.get());
            controller.dispose();
        });
    }

    @Test
    void disposeRestoresEditorAndSilencesStaleCallbacks() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            controller.enter();
            FakeSurface surface = factory.surfaces.get(0);
            Runnable staleClose = factory.closeRequests.get(0);
            JButton staleButton = findButton(host);
            assertNotNull(staleButton);

            controller.dispose();

            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertNull(findButton(host));
            assertEquals(1, host.getComponentCount());
            assertSame(content, host.getComponent(0));
            assertEquals(1, surface.disposeCount.get());
            assertEquals(0, exitRequests.get());

            controller.dispose();
            assertEquals(1, surface.disposeCount.get());

            staleClose.run();
            staleButton.doClick();
            assertEquals(0, exitRequests.get());

            controller.enter();
            controller.exit();
            assertFalse(controller.isFullscreen());
            assertEquals(1, factory.surfaces.size());
            assertEquals(0, exitRequests.get());
            assertEquals(1, surface.disposeCount.get());
        });
    }

    @Test
    void staleCloseRequestDoesNotAffectNextWindow() throws Exception {
        onEdt(() -> {
            JPanel host = new JPanel(new BorderLayout());
            JComponent content = new JPanel(new BorderLayout());
            host.add(content, BorderLayout.CENTER);
            AtomicInteger exitRequests = new AtomicInteger();
            FakeFactory factory = new FakeFactory();
            FullscreenController controller = new FullscreenController(
                    host, content, "工作簿.xlsx", exitRequests::incrementAndGet, factory);

            controller.enter();
            Runnable firstClose = factory.closeRequests.get(0);
            FakeSurface first = factory.surfaces.get(0);

            controller.exit();
            firstClose.run();
            assertEquals(0, exitRequests.get());
            assertFalse(controller.isFullscreen());

            controller.enter();
            FakeSurface second = factory.surfaces.get(1);
            assertTrue(controller.isFullscreen());
            assertSame(second.container, content.getParent());

            firstClose.run();
            assertEquals(0, exitRequests.get());
            assertTrue(controller.isFullscreen());
            assertSame(second.container, content.getParent());

            factory.closeRequests.get(1).run();
            assertEquals(1, exitRequests.get());
            assertTrue(controller.isFullscreen());
            assertSame(second.container, content.getParent());

            controller.dispose();
            assertFalse(controller.isFullscreen());
            assertSame(host, content.getParent());
            assertEquals(1, first.disposeCount.get());
            assertEquals(1, second.disposeCount.get());
            assertEquals(1, exitRequests.get());
        });
    }

    @Test
    void defaultFactoryIsProvided() {
        assertNotNull(FullscreenController.defaultFactory());
    }

    private static JButton findButton(Component root) {
        if (root instanceof JButton button && "返回编辑器".equals(button.getText())) return button;
        if (root instanceof Container container) {
            for (Component child : container.getComponents()) {
                JButton found = findButton(child);
                if (found != null) return found;
            }
        }
        return null;
    }

    private static int brightness(Color color) {
        return (color.getRed() * 299 + color.getGreen() * 587 + color.getBlue() * 114) / 1000;
    }

    private static void onEdt(EdtAction action) throws Exception {
        AtomicReference<Throwable> failure = new AtomicReference<>();
        SwingUtilities.invokeAndWait(() -> {
            try {
                action.run();
            } catch (Throwable thrown) {
                failure.set(thrown);
            }
        });
        Throwable thrown = failure.get();
        if (thrown == null) return;
        if (thrown instanceof Exception exception) throw exception;
        if (thrown instanceof Error error) throw error;
        throw new AssertionError(thrown);
    }

    @FunctionalInterface
    private interface EdtAction {
        void run() throws Exception;
    }

    private static final class FakeFactory implements FullscreenController.Factory {
        final List<FakeSurface> surfaces = new ArrayList<>();
        final List<Runnable> closeRequests = new ArrayList<>();
        final List<String> titles = new ArrayList<>();
        final List<GraphicsConfiguration> configs = new ArrayList<>();
        final Deque<FullscreenController.Surface> pending = new ArrayDeque<>();
        RuntimeException createFailure;

        @Override
        public FullscreenController.Surface create(GraphicsConfiguration config, String title, Runnable requestExit) {
            if (createFailure != null) throw createFailure;
            configs.add(config);
            titles.add(title);
            closeRequests.add(requestExit);
            FullscreenController.Surface next = pending.pollFirst();
            if (next == null) next = new FakeSurface();
            if (next instanceof FakeSurface fake) surfaces.add(fake);
            return next;
        }
    }

    private static final class FakeSurface implements FullscreenController.Surface {
        final JPanel container = new JPanel(new BorderLayout());
        final AtomicInteger showCount = new AtomicInteger();
        final AtomicInteger disposeCount = new AtomicInteger();
        RuntimeException showFailure;
        boolean returnNullContainer;

        @Override
        public Container container() {
            return returnNullContainer ? null : container;
        }

        @Override
        public void showWindow() {
            showCount.incrementAndGet();
            if (showFailure != null) throw showFailure;
        }

        @Override
        public void dispose() {
            disposeCount.incrementAndGet();
        }
    }
}
