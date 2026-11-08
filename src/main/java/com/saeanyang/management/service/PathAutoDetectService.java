package com.saeanyang.management.service;

import org.apache.poi.ss.usermodel.Workbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;

import java.io.File;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.Deque;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;
import java.util.regex.Pattern;

/**
 * 엑셀 명단·로고·주보 이미지 폴더를 컴퓨터에서 찾아 준다.
 *
 * 살피는 곳: exe 가 있는 폴더와 그 위 폴더, 실행한 폴더, 바탕 화면·문서·다운로드(OneDrive 포함).
 * 각 곳에서 3단계 아래 폴더까지만 보고, 너무 오래 걸리지 않도록 볼 파일 수와 시간을 제한한다.
 */
@Service
public class PathAutoDetectService {

    private static final Logger log = LoggerFactory.getLogger(PathAutoDetectService.class);

    private static final int MAX_DEPTH = 3;
    private static final int MAX_ENTRIES = 20_000;
    private static final long MAX_MILLIS = 5_000;
    /** 이름만으로 고른 엑셀 후보 중 실제로 열어 명단 시트를 확인할 최대 개수 */
    private static final int MAX_WORKBOOK_CHECKS = 8;

    private static final Pattern ROSTER_SHEET = Pattern.compile("\\d{2,4}년\\s*명단");
    private static final Set<String> IMAGE_EXT = Set.of("png", "jpg", "jpeg", "gif", "svg");
    private static final Set<String> SKIP_DIRS = Set.of(
            "appdata", "node_modules", "$recycle.bin", "windows", "program files",
            "program files (x86)", "programdata", ".git", ".gradle", "build", "runtime");

    private final ExcelReaderService excelReaderService;

    public PathAutoDetectService(ExcelReaderService excelReaderService) {
        this.excelReaderService = excelReaderService;
    }

    public record DetectedPaths(String excelPath, String logoPath, String illustrationFolder) {}

    public DetectedPaths detect() {
        long started = System.currentTimeMillis();
        List<File> excels = new ArrayList<>();
        List<File> images = new ArrayList<>();
        List<File> imageDirs = new ArrayList<>();
        scan(searchRoots(), excels, images, imageDirs, started);

        File excel = pickExcel(excels);
        File near = excel != null ? excel.getParentFile() : null;
        File logo = pickLogo(images, near);
        File folder = pickIllustrationFolder(imageDirs, near);

        DetectedPaths result = new DetectedPaths(path(excel), path(logo), path(folder));
        log.info("경로 자동 찾기 결과 ({}ms): {}", System.currentTimeMillis() - started, result);
        return result;
    }

    // ===== 살필 위치 =====

    List<File> searchRoots() {
        Set<File> roots = new LinkedHashSet<>();
        String appPath = System.getProperty("jpackage.app-path");
        if (appPath != null && !appPath.isBlank()) {
            File exeDir = new File(appPath).getAbsoluteFile().getParentFile();
            addIfDir(roots, exeDir);
            if (exeDir != null) addIfDir(roots, exeDir.getParentFile());
        }
        addIfDir(roots, new File(System.getProperty("user.dir")));

        File home = new File(System.getProperty("user.home"));
        for (String name : List.of("Desktop", "바탕 화면", "Documents", "문서", "Downloads", "다운로드")) {
            addIfDir(roots, new File(home, name));
            addIfDir(roots, new File(new File(home, "OneDrive"), name));
        }
        return new ArrayList<>(roots);
    }

    private static void addIfDir(Set<File> roots, File dir) {
        if (dir != null && dir.isDirectory()) {
            roots.add(dir.getAbsoluteFile());
        }
    }

    // ===== 훑기 =====

    private record DirAtDepth(File dir, int depth) {}

    private void scan(List<File> roots, List<File> excels, List<File> images, List<File> imageDirs, long started) {
        int seen = 0;
        Set<String> visited = new LinkedHashSet<>();
        for (File root : roots) {
            Deque<DirAtDepth> queue = new ArrayDeque<>();
            queue.add(new DirAtDepth(root, 0));
            while (!queue.isEmpty()) {
                DirAtDepth next = queue.poll();
                File dir = next.dir();
                int depth = next.depth();
                if (!visited.add(dir.getAbsolutePath().toLowerCase(Locale.ROOT))) continue;
                File[] children = dir.listFiles();
                if (children == null) continue;

                boolean hasImage = false;
                for (File child : children) {
                    if (++seen > MAX_ENTRIES || System.currentTimeMillis() - started > MAX_MILLIS) {
                        log.info("경로 자동 찾기: 검색 한도에 도달해 멈춥니다.");
                        return;
                    }
                    String name = child.getName();
                    if (name.startsWith(".") || name.startsWith("~$")) continue;
                    if (child.isDirectory()) {
                        if (depth < MAX_DEPTH && !SKIP_DIRS.contains(name.toLowerCase(Locale.ROOT))) {
                            queue.add(new DirAtDepth(child, depth + 1));
                        }
                        continue;
                    }
                    String ext = extension(name);
                    if (ext.equals("xlsx") || ext.equals("xls")) {
                        excels.add(child);
                    } else if (IMAGE_EXT.contains(ext)) {
                        images.add(child);
                        hasImage = true;
                    }
                }
                if (hasImage) imageDirs.add(dir);
            }
        }
    }

    // ===== 고르기 =====

    private File pickExcel(List<File> excels) {
        List<File> candidates = new ArrayList<>(excels);
        candidates.sort(Comparator.comparingInt(PathAutoDetectService::excelNameScore).reversed()
                .thenComparing(Comparator.comparingLong(File::lastModified).reversed()));

        int checks = 0;
        for (File file : candidates) {
            if (checks++ >= MAX_WORKBOOK_CHECKS) break;
            if (hasRosterSheet(file)) {
                return file;
            }
        }
        return null;
    }

    static int excelNameScore(File file) {
        String name = file.getName();
        int score = 0;
        if (name.contains("명단")) score += 3;
        if (name.contains("주보")) score += 2;
        if (name.contains("청년") || name.contains("교회") || name.contains("출석")) score += 1;
        return score;
    }

    private boolean hasRosterSheet(File file) {
        try (Workbook workbook = excelReaderService.openWorkbook(file.getAbsolutePath())) {
            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                if (ROSTER_SHEET.matcher(workbook.getSheetName(i)).find()) {
                    return true;
                }
            }
        } catch (Exception e) {
            log.debug("엑셀 확인 실패: {}", file, e);
        }
        return false;
    }

    private File pickLogo(List<File> images, File near) {
        return images.stream()
                .filter(f -> {
                    String n = f.getName().toLowerCase(Locale.ROOT);
                    return n.contains("로고") || n.contains("logo");
                })
                .min(Comparator.comparingInt((File f) -> distance(f.getParentFile(), near))
                        .thenComparing(Comparator.comparingLong(File::lastModified).reversed()))
                .orElse(null);
    }

    private File pickIllustrationFolder(List<File> imageDirs, File near) {
        return imageDirs.stream()
                .filter(d -> illustrationNameScore(d) > 0)
                .min(Comparator.comparingInt((File d) -> -illustrationNameScore(d))
                        .thenComparingInt(d -> distance(d, near)))
                .orElse(null);
    }

    static int illustrationNameScore(File dir) {
        String n = dir.getName().toLowerCase(Locale.ROOT).replace(" ", "");
        if (n.contains("일러스트") || n.contains("illustration") || n.contains("주보이미지")) return 3;
        if (n.contains("주보") || n.contains("배경")) return 2;
        if (n.contains("이미지") || n.contains("image")) return 1;
        return 0;
    }

    /** 두 폴더가 얼마나 떨어져 있나 (같으면 0, 기준이 없으면 큰 값) */
    private static int distance(File dir, File near) {
        if (dir == null || near == null) return 100;
        String a = dir.getAbsolutePath();
        String b = near.getAbsolutePath();
        if (a.equalsIgnoreCase(b)) return 0;
        if (a.toLowerCase(Locale.ROOT).startsWith(b.toLowerCase(Locale.ROOT) + File.separator)) return 1;
        File parent = near.getParentFile();
        if (parent != null && a.toLowerCase(Locale.ROOT).startsWith(parent.getAbsolutePath().toLowerCase(Locale.ROOT) + File.separator)) return 2;
        return 50;
    }

    private static String extension(String name) {
        int dot = name.lastIndexOf('.');
        return dot < 0 ? "" : name.substring(dot + 1).toLowerCase(Locale.ROOT);
    }

    private static String path(File file) {
        return file == null ? null : file.getAbsolutePath();
    }
}
