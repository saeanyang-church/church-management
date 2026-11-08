package com.saeanyang.management.service;

import org.springframework.stereotype.Service;

import javax.swing.*;
import javax.swing.filechooser.FileNameExtensionFilter;
import java.awt.*;
import java.io.File;
import java.lang.reflect.InvocationTargetException;
import java.util.concurrent.atomic.AtomicReference;

/**
 * 이 컴퓨터 화면에 윈도우 파일 선택 창을 띄운다.
 * 프로그램과 브라우저가 같은 컴퓨터에서 돌기 때문에 가능한 방식이다.
 */
@Service
public class NativeFileChooser {

    public enum Kind { EXCEL, IMAGE, FOLDER }

    /** 한 번에 하나의 선택 창만 띄운다. */
    private final Object lock = new Object();

    /**
     * 선택 창을 띄우고 고른 경로를 돌려준다. 취소하면 null.
     * @throws IllegalStateException 화면이 없는 환경(서버·테스트)일 때
     */
    public String choose(Kind kind, String currentPath) {
        if (GraphicsEnvironment.isHeadless()) {
            throw new IllegalStateException("이 환경에서는 파일 선택 창을 띄울 수 없습니다. 경로를 직접 입력해 주세요.");
        }
        synchronized (lock) {
            AtomicReference<String> result = new AtomicReference<>();
            try {
                SwingUtilities.invokeAndWait(() -> result.set(showDialog(kind, currentPath)));
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                return null;
            } catch (InvocationTargetException e) {
                throw new IllegalStateException("파일 선택 창을 띄우지 못했습니다: " + e.getCause().getMessage(), e.getCause());
            }
            return result.get();
        }
    }

    private static String showDialog(Kind kind, String currentPath) {
        try {
            UIManager.setLookAndFeel(UIManager.getSystemLookAndFeelClassName());
        } catch (Exception ignored) {
            // 기본 모양으로 띄운다
        }

        JFileChooser chooser = new JFileChooser();
        File start = startDirectory(currentPath);
        if (start != null) {
            chooser.setCurrentDirectory(start);
        }
        switch (kind) {
            case EXCEL -> {
                chooser.setDialogTitle("명단 엑셀 파일 선택");
                chooser.setFileFilter(new FileNameExtensionFilter("엑셀 파일 (*.xlsx, *.xls)", "xlsx", "xls"));
            }
            case IMAGE -> {
                chooser.setDialogTitle("로고 이미지 선택");
                chooser.setFileFilter(new FileNameExtensionFilter("이미지 (*.png, *.jpg, *.gif, *.svg)",
                        "png", "jpg", "jpeg", "gif", "svg"));
            }
            case FOLDER -> {
                chooser.setDialogTitle("주보 이미지 폴더 선택");
                chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
            }
        }

        // 브라우저 뒤에 숨지 않도록 항상 위에 뜨는 보이지 않는 창을 주인으로 삼는다
        JFrame owner = new JFrame();
        owner.setUndecorated(true);
        owner.setAlwaysOnTop(true);
        owner.setLocationRelativeTo(null);
        owner.setVisible(true);
        owner.toFront();
        try {
            int answer = chooser.showOpenDialog(owner);
            if (answer != JFileChooser.APPROVE_OPTION || chooser.getSelectedFile() == null) {
                return null;
            }
            return chooser.getSelectedFile().getAbsolutePath();
        } finally {
            owner.dispose();
        }
    }

    private static File startDirectory(String currentPath) {
        if (currentPath == null || currentPath.isBlank()) {
            return null;
        }
        File current = new File(currentPath.trim());
        if (current.isDirectory()) {
            return current;
        }
        File parent = current.getParentFile();
        return parent != null && parent.isDirectory() ? parent : null;
    }
}
