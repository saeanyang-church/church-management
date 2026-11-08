package com.saeanyang.management.service;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.boot.ApplicationArguments;
import org.springframework.boot.ApplicationRunner;
import org.springframework.core.annotation.Order;
import org.springframework.stereotype.Component;

import java.io.File;

/**
 * 프로그램이 켜질 때 경로가 비어 있거나 가리키는 파일이 사라졌으면 자동으로 찾아 채운다.
 * 이미 맞게 설정된 경로는 건드리지 않는다. 브라우저를 열기 전에 끝나도록 순서를 앞에 둔다.
 */
@Component
@Order(0)
public class StartupPathFiller implements ApplicationRunner {

    private static final Logger log = LoggerFactory.getLogger(StartupPathFiller.class);

    private final TextConfigService textConfigService;
    private final PathAutoDetectService autoDetectService;

    @Value("${bulletin.auto-detect.enabled:true}")
    private boolean enabled;

    @Value("${bulletin.excel.path:}")
    private String excelDefault;

    @Value("${bulletin.logo.path:}")
    private String logoDefault;

    @Value("${bulletin.illustration.folder:}")
    private String illustrationDefault;

    public StartupPathFiller(TextConfigService textConfigService, PathAutoDetectService autoDetectService) {
        this.textConfigService = textConfigService;
        this.autoDetectService = autoDetectService;
    }

    @Override
    public void run(ApplicationArguments args) {
        if (!enabled) {
            return;
        }
        boolean needExcel = !isFile(textConfigService.getPathConfig("excelPath", excelDefault));
        boolean needLogo = !isFile(textConfigService.getPathConfig("logoPath", logoDefault));
        boolean needFolder = !isDirectory(textConfigService.getPathConfig("illustrationFolder", illustrationDefault));
        if (!needExcel && !needLogo && !needFolder) {
            return;
        }

        try {
            PathAutoDetectService.DetectedPaths found = autoDetectService.detect();
            String excel = needExcel ? found.excelPath() : null;
            String logo = needLogo ? found.logoPath() : null;
            String folder = needFolder ? found.illustrationFolder() : null;
            if (excel != null || logo != null || folder != null) {
                textConfigService.updatePathConfigs(excel, logo, folder);
                log.info("경로를 자동으로 채웠습니다. 엑셀={}, 로고={}, 이미지 폴더={}", excel, logo, folder);
            }
        } catch (RuntimeException e) {
            // 자동 찾기는 편의 기능이라 실패해도 프로그램 시작은 막지 않는다
            log.warn("경로 자동 찾기 실패", e);
        }
    }

    private static boolean isFile(String path) {
        return path != null && !path.isBlank() && new File(path.trim()).isFile();
    }

    private static boolean isDirectory(String path) {
        return path != null && !path.isBlank() && new File(path.trim()).isDirectory();
    }
}
