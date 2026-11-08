package com.saeanyang.management.controller;

import com.saeanyang.management.service.NativeFileChooser;
import com.saeanyang.management.service.PathAutoDetectService;
import com.saeanyang.management.service.SettingsBackupService;
import jakarta.servlet.http.HttpServletRequest;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RestController;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.HashMap;
import java.util.Map;

/**
 * 경로 설정을 돕는 API — 파일 선택 창, 자동 찾기, 설정 내보내기·불러오기.
 */
@RestController
public class SettingsController {

    private static final Logger log = LoggerFactory.getLogger(SettingsController.class);
    /** 불러올 설정 파일의 최대 크기 (대표기도 순번이 많아도 이보다 훨씬 작다) */
    private static final int MAX_IMPORT_CHARS = 5 * 1024 * 1024;

    private final NativeFileChooser fileChooser;
    private final PathAutoDetectService autoDetectService;
    private final SettingsBackupService backupService;

    public SettingsController(NativeFileChooser fileChooser,
                              PathAutoDetectService autoDetectService,
                              SettingsBackupService backupService) {
        this.fileChooser = fileChooser;
        this.autoDetectService = autoDetectService;
        this.backupService = backupService;
    }

    public record BrowseRequest(String kind, String currentPath) {}

    /** 이 컴퓨터 화면에 파일 선택 창을 띄운다. 취소하면 path 가 null. */
    @PostMapping("/api/config/browse")
    public ResponseEntity<Map<String, Object>> browse(@RequestBody BrowseRequest request, HttpServletRequest http) {
        if (!AppControlController.isTrustedLocalRequest(http)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }
        NativeFileChooser.Kind kind;
        try {
            kind = NativeFileChooser.Kind.valueOf(request == null || request.kind() == null ? "" : request.kind());
        } catch (IllegalArgumentException e) {
            return ResponseEntity.badRequest().body(Map.of("error", "알 수 없는 종류입니다."));
        }
        try {
            Map<String, Object> body = new HashMap<>();
            body.put("path", fileChooser.choose(kind, request.currentPath()));
            return ResponseEntity.ok(body);
        } catch (IllegalStateException e) {
            log.warn("파일 선택 창 오류", e);
            return ResponseEntity.status(HttpStatus.SERVICE_UNAVAILABLE).body(Map.of("error", e.getMessage()));
        }
    }

    /** 컴퓨터에서 명단 엑셀·로고·주보 이미지 폴더를 찾아 돌려준다 (저장은 하지 않는다). */
    @GetMapping("/api/config/paths/detect")
    public PathAutoDetectService.DetectedPaths detect() {
        return autoDetectService.detect();
    }

    /** 지금 설정을 파일 하나로 내려받는다. */
    @GetMapping("/api/config/export")
    public ResponseEntity<byte[]> exportSettings() {
        try {
            byte[] body = backupService.exportSettings().getBytes(StandardCharsets.UTF_8);
            String fileName = "주보설정-" + LocalDate.now().format(DateTimeFormatter.BASIC_ISO_DATE) + ".json";
            return ResponseEntity.ok()
                    .contentType(MediaType.APPLICATION_JSON)
                    .header(HttpHeaders.CONTENT_DISPOSITION,
                            ContentDisposition.attachment().filename(fileName, StandardCharsets.UTF_8).build().toString())
                    .body(body);
        } catch (IOException e) {
            log.error("설정 내보내기 실패", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /** 내보냈던 설정 파일 내용을 받아 지금 설정을 바꾼다. */
    @PostMapping(value = "/api/config/import", consumes = MediaType.ALL_VALUE)
    public ResponseEntity<Map<String, Object>> importSettings(@RequestBody String json, HttpServletRequest http) {
        if (!AppControlController.isTrustedLocalRequest(http)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }
        if (json == null || json.isBlank() || json.length() > MAX_IMPORT_CHARS) {
            return ResponseEntity.badRequest().body(Map.of("error", "설정 파일이 비어 있거나 너무 큽니다."));
        }
        try {
            SettingsBackupService.ImportResult result = backupService.importSettings(json);
            return ResponseEntity.ok(Map.of(
                    "textEntries", result.textEntries(),
                    "representativePrayerImported", result.representativePrayerImported()));
        } catch (IllegalArgumentException e) {
            return ResponseEntity.badRequest().body(Map.of("error", e.getMessage()));
        } catch (IOException e) {
            log.error("설정 불러오기 실패", e);
            return ResponseEntity.internalServerError().body(Map.of("error", "설정을 저장하지 못했습니다: " + e.getMessage()));
        }
    }
}
