package com.saeanyang.management.app;

import java.io.File;
import java.io.IOException;
import java.net.InetAddress;
import java.net.InetSocketAddress;
import java.net.ServerSocket;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.time.Duration;
import java.util.Locale;
import java.util.Optional;

/**
 * 프로그램이 한 번에 하나만 돌도록 한다.
 *
 * exe 를 다시 실행하면 이미 떠 있는 프로그램(트레이에 남아 있거나 멈춘 것)을 끄고 새로 시작한다.
 * 1. 떠 있는 프로그램에 종료 요청을 보낸다.
 * 2. 그래도 포트가 안 비면 기록해 둔 프로세스 번호(PID)로 강제 종료한다.
 */
public final class AppInstanceGuard {

    /** 종료 요청에 붙이는 머리글. 다른 웹페이지가 몰래 종료 요청을 보내지 못하게 한다. */
    public static final String CONTROL_HEADER = "X-Church-Management";
    public static final String CONTROL_HEADER_VALUE = "1";

    private static final Duration GRACEFUL_WAIT = Duration.ofSeconds(10);
    private static final Duration FORCE_WAIT = Duration.ofSeconds(5);
    private static final long POLL_MILLIS = 250;

    private AppInstanceGuard() {
    }

    public static File appHomeDir() {
        return new File(System.getProperty("user.home"), ".church-management");
    }

    public static File pidFile() {
        return new File(appHomeDir(), "app.pid");
    }

    public static File logFile() {
        return new File(new File(appHomeDir(), "logs"), "app.log");
    }

    /**
     * 포트를 비운다. 비우는 데 성공하면 true.
     */
    public static boolean takeOverPort(int port) {
        if (isPortFree(port)) {
            return true;
        }
        System.out.println("포트 " + port + " 에 이미 프로그램이 떠 있습니다. 종료 요청을 보냅니다.");
        requestShutdown(port);
        if (waitUntilFree(port, GRACEFUL_WAIT)) {
            return true;
        }

        Optional<ProcessHandle> previous = readPreviousProcess();
        if (previous.isPresent()) {
            System.out.println("응답이 없어 이전 프로그램(PID " + previous.get().pid() + ")을 강제 종료합니다.");
            previous.get().destroyForcibly();
            return waitUntilFree(port, FORCE_WAIT);
        }
        return false;
    }

    public static void writePidFile() {
        try {
            File file = pidFile();
            Files.createDirectories(file.getParentFile().toPath());
            Files.writeString(file.toPath(), String.valueOf(ProcessHandle.current().pid()), StandardCharsets.UTF_8);
        } catch (IOException e) {
            System.err.println("PID 파일 기록 실패: " + e.getMessage());
        }
    }

    static boolean isPortFree(int port) {
        try (ServerSocket socket = new ServerSocket()) {
            socket.setReuseAddress(false);
            socket.bind(new InetSocketAddress(port));
            return true;
        } catch (IOException e) {
            return false;
        }
    }

    private static boolean waitUntilFree(int port, Duration timeout) {
        long deadline = System.nanoTime() + timeout.toNanos();
        while (System.nanoTime() < deadline) {
            if (isPortFree(port)) {
                return true;
            }
            try {
                Thread.sleep(POLL_MILLIS);
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                return false;
            }
        }
        return isPortFree(port);
    }

    private static void requestShutdown(int port) {
        try {
            HttpClient client = HttpClient.newBuilder().connectTimeout(Duration.ofSeconds(2)).build();
            HttpRequest request = HttpRequest.newBuilder()
                    .uri(URI.create("http://" + InetAddress.getLoopbackAddress().getHostAddress() + ":" + port + "/api/app/shutdown"))
                    .timeout(Duration.ofSeconds(3))
                    .header(CONTROL_HEADER, CONTROL_HEADER_VALUE)
                    .POST(HttpRequest.BodyPublishers.noBody())
                    .build();
            client.send(request, HttpResponse.BodyHandlers.discarding());
        } catch (IOException e) {
            System.out.println("종료 요청 응답 없음: " + e.getMessage());
        } catch (InterruptedException e) {
            Thread.currentThread().interrupt();
        }
    }

    /**
     * 지난번에 기록한 PID 가 아직 살아 있고, 이 프로그램(ChurchManagement 또는 java)으로 보일 때만 돌려준다.
     * PID 가 다른 프로그램에 재사용됐을 수 있으므로 실행 파일 이름을 확인한다.
     */
    private static Optional<ProcessHandle> readPreviousProcess() {
        File file = pidFile();
        if (!file.isFile()) {
            return Optional.empty();
        }
        try {
            long pid = Long.parseLong(Files.readString(file.toPath(), StandardCharsets.UTF_8).trim());
            if (pid == ProcessHandle.current().pid()) {
                return Optional.empty();
            }
            return ProcessHandle.of(pid)
                    .filter(ProcessHandle::isAlive)
                    .filter(AppInstanceGuard::looksLikeThisApp);
        } catch (IOException | NumberFormatException e) {
            return Optional.empty();
        }
    }

    private static boolean looksLikeThisApp(ProcessHandle handle) {
        String command = handle.info().command().orElse("").toLowerCase(Locale.ROOT);
        String name = new File(command).getName();
        return name.startsWith("churchmanagement") || name.startsWith("java");
    }
}
