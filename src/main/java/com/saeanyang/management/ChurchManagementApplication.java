package com.saeanyang.management;

import com.saeanyang.management.app.AppInstanceGuard;
import io.github.cdimascio.dotenv.Dotenv;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.context.ConfigurableApplicationContext;
import org.springframework.boot.ApplicationRunner;
import org.springframework.context.annotation.Bean;
import org.springframework.core.annotation.Order;

import javax.swing.*;
import java.awt.*;
import java.io.File;
import java.net.URI;
import java.util.ArrayList;
import java.util.List;

@SpringBootApplication
public class ChurchManagementApplication {

    /** 기본 8082. 시험할 때는 -Dserver.port=… 로 바꿀 수 있다 (application.yml 의 server.port 보다 우선한다). */
    public static final int PORT = Integer.getInteger("server.port", 8082);
    private static final String APP_URL = "http://localhost:" + PORT + "/bulletin";

    private static volatile ConfigurableApplicationContext context;
    private static String[] launchArgs = new String[0];
    /** 재시작으로 다시 뜰 때는 브라우저 창을 새로 열지 않는다(열려 있던 화면이 스스로 새로고침한다). */
    private static volatile boolean restarting = false;
    private static volatile TrayIcon trayIcon;

    public static void main(String[] args) {
        // AWT가 초기화되기 전에 반드시 설정해야 트레이/파일다이얼로그가 동작한다
        System.setProperty("java.awt.headless", "false");

        // macOS 독(Dock)에서 앱 이름 표시 (다른 OS에서는 무시됨)
        if (System.getProperty("os.name", "").toLowerCase().contains("mac")) {
            System.setProperty("apple.awt.application.name", "ChurchManagement");
        }

        launchArgs = args;
        loadDotenvFiles();

        // 이미 떠 있는 프로그램이 있으면 끄고 새로 시작한다 (exe 를 다시 누르면 재시작)
        if (!AppInstanceGuard.takeOverPort(PORT)) {
            showStartupError("포트 " + PORT + " 을(를) 다른 프로그램이 사용 중이라 시작할 수 없습니다.\n"
                    + "컴퓨터를 다시 시작한 뒤 실행해 주세요.");
            System.exit(1);
            return;
        }
        AppInstanceGuard.writePidFile();

        try {
            context = SpringApplication.run(ChurchManagementApplication.class, args);
        } catch (Throwable e) {
            e.printStackTrace();
            showStartupError("프로그램을 시작하지 못했습니다.\n" + rootMessage(e));
            System.exit(1);
        }
    }

    /**
     * .env 파일을 읽는다. exe 를 어디서 실행하든 찾을 수 있도록 세 곳을 본다.
     * 앞에 있는 곳이 우선한다: 실행한 폴더 → exe 가 있는 폴더 → 사용자 폴더의 .church-management
     */
    private static void loadDotenvFiles() {
        List<File> dirs = new ArrayList<>();
        dirs.add(new File(System.getProperty("user.dir")));
        String appPath = System.getProperty("jpackage.app-path");
        if (appPath != null && !appPath.isBlank()) {
            dirs.add(new File(appPath).getAbsoluteFile().getParentFile());
        }
        dirs.add(AppInstanceGuard.appHomeDir());

        for (File dir : dirs) {
            if (dir == null || !new File(dir, ".env").isFile()) continue;
            try {
                Dotenv dotenv = Dotenv.configure().directory(dir.getAbsolutePath()).ignoreIfMalformed().load();
                dotenv.entries(Dotenv.Filter.DECLARED_IN_ENV_FILE).forEach(entry -> {
                    if (System.getProperty(entry.getKey()) == null) {
                        System.setProperty(entry.getKey(), entry.getValue());
                    }
                });
            } catch (RuntimeException e) {
                System.err.println(".env 읽기 실패(" + dir + "): " + e.getMessage());
            }
        }
    }

    /** 서버 시작 완료 후 브라우저 열기 + 트레이 아이콘 등록 */
    @Bean
    @Order(10) // 경로 자동 채우기(StartupPathFiller) 다음에 브라우저를 연다
    public ApplicationRunner appStartedRunner() {
        return args -> {
            if (!restarting) {
                openBrowser(APP_URL);
            }
            restarting = false;
            setupSystemTray();
        };
    }

    /**
     * 프로그램을 다시 시작한다. 같은 프로세스 안에서 서버를 내렸다가 다시 올리므로
     * 엑셀·설정·대표기도 파일을 모두 새로 읽는다.
     */
    public static synchronized void restart() {
        Thread thread = new Thread(() -> {
            restarting = true;
            pauseForResponse();
            try {
                if (context != null) {
                    context.close();
                }
                context = SpringApplication.run(ChurchManagementApplication.class, launchArgs);
            } catch (Throwable e) {
                e.printStackTrace();
                restarting = false;
                showStartupError("재시작에 실패했습니다.\n" + rootMessage(e) + "\n프로그램을 다시 실행해 주세요.");
                System.exit(1);
            }
        }, "app-restart");
        thread.setDaemon(false);
        thread.start();
    }

    /** 프로그램을 완전히 끝낸다. */
    public static void shutdown() {
        Thread thread = new Thread(() -> {
            pauseForResponse();
            removeTrayIcon();
            int code = context != null ? SpringApplication.exit(context, () -> 0) : 0;
            System.exit(code);
        }, "app-shutdown");
        thread.setDaemon(false);
        thread.start();
    }

    /** 재시작·종료를 요청한 화면에 응답이 먼저 돌아가도록 잠깐 기다린다. */
    private static void pauseForResponse() {
        try {
            Thread.sleep(300);
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
        }
    }

    private static String rootMessage(Throwable e) {
        Throwable root = e;
        while (root.getCause() != null && root.getCause() != root) {
            root = root.getCause();
        }
        String message = root.getMessage() != null ? root.getMessage() : root.getClass().getSimpleName();
        return message + "\n\n자세한 기록: " + AppInstanceGuard.logFile().getAbsolutePath();
    }

    private static void showStartupError(String message) {
        System.err.println(message);
        if (GraphicsEnvironment.isHeadless()) {
            return;
        }
        try {
            JOptionPane.showMessageDialog(null, message, "주보 관리 - 시작 오류", JOptionPane.ERROR_MESSAGE);
        } catch (Throwable ignored) {
            // 안내 창을 띄울 수 없는 환경이면 로그만 남긴다
        }
    }

    private static void openBrowser(String url) {
        try {
            if (Desktop.isDesktopSupported() && Desktop.getDesktop().isSupported(Desktop.Action.BROWSE)) {
                Desktop.getDesktop().browse(new URI(url));
            }
        } catch (Exception e) {
            System.err.println("브라우저 자동 실행 실패: " + e.getMessage());
        }
    }

    private static synchronized void setupSystemTray() {
        if (trayIcon != null) {
            return; // 재시작할 때 트레이 아이콘이 겹쳐 생기지 않게 한다
        }
        if (GraphicsEnvironment.isHeadless() || !SystemTray.isSupported()) {
            System.out.println("시스템 트레이를 지원하지 않는 환경입니다.");
            return;
        }

        // 트레이 아이콘 이미지 생성 (16x16 단색 원)
        java.net.URL iconUrl = ChurchManagementApplication.class.getResource("/static/tray-icon.png");
        Image iconImage = (iconUrl != null)
            ? Toolkit.getDefaultToolkit().createImage(iconUrl)
            : createDefaultTrayIcon();

        PopupMenu menu = new PopupMenu();

        MenuItem openItem = new MenuItem("주보 열기");
        openItem.addActionListener(e -> openBrowser(APP_URL));

        MenuItem restartItem = new MenuItem("재시작");
        restartItem.addActionListener(e -> {
            restart();
            // 트레이에서 누른 경우에는 화면이 없을 수 있으니 다 뜬 뒤 브라우저를 연다
            new Thread(() -> {
                waitForServer();
                openBrowser(APP_URL);
            }, "open-after-restart").start();
        });

        MenuItem exitItem = new MenuItem("종료");
        exitItem.addActionListener(e -> shutdown());

        menu.add(openItem);
        menu.add(restartItem);
        menu.addSeparator();
        menu.add(exitItem);

        TrayIcon icon = new TrayIcon(iconImage, "주보 관리", menu);
        icon.setImageAutoSize(true);
        icon.addActionListener(e -> openBrowser(APP_URL)); // 더블클릭

        try {
            SystemTray.getSystemTray().add(icon);
            trayIcon = icon;
        } catch (AWTException e) {
            System.err.println("트레이 아이콘 등록 실패: " + e.getMessage());
        }
    }

    private static void waitForServer() {
        for (int i = 0; i < 120; i++) {
            try {
                Thread.sleep(500);
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                return;
            }
            if (!restarting && context != null && context.isActive()) {
                return;
            }
        }
    }

    private static synchronized void removeTrayIcon() {
        if (trayIcon != null && SystemTray.isSupported()) {
            SystemTray.getSystemTray().remove(trayIcon);
            trayIcon = null;
        }
    }

    /** 리소스 파일이 없을 때 사용할 기본 트레이 아이콘 (16x16 녹색 원) */
    private static Image createDefaultTrayIcon() {
        int size = 16;
        java.awt.image.BufferedImage img =
            new java.awt.image.BufferedImage(size, size, java.awt.image.BufferedImage.TYPE_INT_ARGB);
        Graphics2D g2 = img.createGraphics();
        g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
        g2.setColor(new Color(76, 175, 80));
        g2.fillOval(1, 1, size - 2, size - 2);
        g2.dispose();
        return img;
    }
}
