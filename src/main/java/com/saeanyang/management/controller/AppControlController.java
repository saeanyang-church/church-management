package com.saeanyang.management.controller;

import com.saeanyang.management.ChurchManagementApplication;
import com.saeanyang.management.app.AppInstanceGuard;
import jakarta.servlet.http.HttpServletRequest;
import org.springframework.http.HttpStatus;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RestController;

import java.net.InetAddress;
import java.net.UnknownHostException;
import java.util.Map;

/**
 * 프로그램 재시작·종료 API.
 * 이 컴퓨터에서 보낸 요청이고 전용 머리글이 붙은 경우에만 받는다.
 * (머리글을 요구하면 다른 웹사이트가 브라우저를 통해 몰래 보낸 요청은 막힌다)
 */
@RestController
public class AppControlController {

    @GetMapping("/api/app/status")
    public Map<String, String> status() {
        return Map.of("app", "church-management");
    }

    @PostMapping("/api/app/restart")
    public ResponseEntity<Map<String, String>> restart(HttpServletRequest request) {
        if (!isTrustedLocalRequest(request)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }
        ChurchManagementApplication.restart();
        return ResponseEntity.accepted().body(Map.of("status", "restarting"));
    }

    @PostMapping("/api/app/shutdown")
    public ResponseEntity<Map<String, String>> shutdown(HttpServletRequest request) {
        if (!isTrustedLocalRequest(request)) {
            return ResponseEntity.status(HttpStatus.FORBIDDEN).build();
        }
        ChurchManagementApplication.shutdown();
        return ResponseEntity.accepted().body(Map.of("status", "shutting-down"));
    }

    static boolean isTrustedLocalRequest(HttpServletRequest request) {
        if (!AppInstanceGuard.CONTROL_HEADER_VALUE.equals(request.getHeader(AppInstanceGuard.CONTROL_HEADER))) {
            return false;
        }
        try {
            return InetAddress.getByName(request.getRemoteAddr()).isLoopbackAddress();
        } catch (UnknownHostException e) {
            return false;
        }
    }
}
