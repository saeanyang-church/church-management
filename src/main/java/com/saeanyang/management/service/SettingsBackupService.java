package com.saeanyang.management.service;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.stereotype.Service;
import tools.jackson.core.JacksonException;
import tools.jackson.databind.JsonNode;
import tools.jackson.databind.json.JsonMapper;
import tools.jackson.databind.node.ObjectNode;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.Reader;
import java.io.Writer;
import java.io.InputStreamReader;
import java.io.OutputStreamWriter;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;
import java.time.Instant;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.Map;
import java.util.Properties;
import java.util.TreeMap;

/**
 * 지금 쓰는 설정(엑셀·로고·이미지 경로, 주보 문구, 대표기도 순번)을 파일 하나로 내보내고 다시 불러온다.
 * 다른 컴퓨터로 옮기거나, 잘 쓰던 설정으로 되돌릴 때 쓴다.
 */
@Service
public class SettingsBackupService {

    private static final Logger log = LoggerFactory.getLogger(SettingsBackupService.class);

    static final String FORMAT = "church-management-settings";
    static final int VERSION = 1;
    private static final DateTimeFormatter BACKUP_STAMP = DateTimeFormatter.ofPattern("yyyyMMdd-HHmmss");

    private final TextConfigService textConfigService;
    private final RepresentativePrayerService representativePrayerService;
    private final JsonMapper jsonMapper = JsonMapper.builder().build();

    public SettingsBackupService(TextConfigService textConfigService,
                                 RepresentativePrayerService representativePrayerService) {
        this.textConfigService = textConfigService;
        this.representativePrayerService = representativePrayerService;
    }

    /** 설정을 JSON 글자로 만든다. */
    public String exportSettings() throws IOException {
        ObjectNode root = jsonMapper.createObjectNode();
        root.put("format", FORMAT);
        root.put("version", VERSION);
        root.put("exportedAt", Instant.now().toString());

        ObjectNode text = root.putObject("textConfig");
        readProperties(textConfigService.getConfigFile()).forEach(text::put);

        File prayerFile = representativePrayerService.getConfigFile();
        if (prayerFile.isFile() && prayerFile.length() > 0) {
            try {
                root.set("representativePrayer", jsonMapper.readTree(prayerFile));
            } catch (JacksonException e) {
                throw new IOException("대표기도 설정 파일을 읽을 수 없습니다: " + e.getOriginalMessage(), e);
            }
        } else {
            root.putNull("representativePrayer");
        }
        return jsonMapper.writerWithDefaultPrettyPrinter().writeValueAsString(root);
    }

    public record ImportResult(int textEntries, boolean representativePrayerImported) {}

    /**
     * 내보냈던 JSON 을 불러와 지금 설정을 바꾼다. 바꾸기 전 파일은 같은 폴더에 .bak-날짜 로 남긴다.
     */
    public ImportResult importSettings(String json) throws IOException {
        JsonNode root;
        try {
            root = jsonMapper.readTree(json);
        } catch (JacksonException e) {
            throw new IllegalArgumentException("설정 파일 형식이 올바르지 않습니다 (JSON 이 아닙니다).");
        }
        if (root == null || !FORMAT.equals(root.path("format").asString(""))) {
            throw new IllegalArgumentException("주보 관리 프로그램에서 내보낸 설정 파일이 아닙니다.");
        }
        JsonNode text = root.path("textConfig");
        if (!text.isObject()) {
            throw new IllegalArgumentException("설정 파일에 문구·경로 설정(textConfig)이 없습니다.");
        }

        Map<String, String> entries = new TreeMap<>();
        for (Map.Entry<String, JsonNode> field : text.properties()) {
            JsonNode value = field.getValue();
            entries.put(field.getKey(), value.isNull() ? "" : value.asString());
        }

        String stamp = LocalDateTime.now().format(BACKUP_STAMP);
        File textFile = textConfigService.getConfigFile();
        backup(textFile, stamp);
        writeProperties(textFile, entries);

        boolean prayerImported = false;
        JsonNode prayer = root.path("representativePrayer");
        if (prayer.isObject()) {
            File prayerFile = representativePrayerService.getConfigFile();
            backup(prayerFile, stamp);
            ensureParent(prayerFile);
            jsonMapper.writerWithDefaultPrettyPrinter().writeValue(prayerFile, prayer);
            prayerImported = true;
        }
        log.info("설정 불러오기 완료: 문구·경로 {}개, 대표기도 {}", entries.size(), prayerImported ? "포함" : "없음");
        return new ImportResult(entries.size(), prayerImported);
    }

    private static Map<String, String> readProperties(File file) throws IOException {
        Map<String, String> map = new TreeMap<>();
        if (!file.isFile()) {
            return map;
        }
        Properties props = new Properties();
        try (InputStream in = Files.newInputStream(file.toPath());
             Reader reader = new InputStreamReader(in, StandardCharsets.UTF_8)) {
            props.load(reader);
        }
        for (String key : props.stringPropertyNames()) {
            map.put(key, props.getProperty(key));
        }
        return map;
    }

    private static void writeProperties(File file, Map<String, String> entries) throws IOException {
        Properties props = new Properties();
        entries.forEach(props::setProperty);
        ensureParent(file);
        File temp = new File(file.getParentFile(), file.getName() + ".tmp");
        try (OutputStream out = Files.newOutputStream(temp.toPath());
             Writer writer = new OutputStreamWriter(out, StandardCharsets.UTF_8)) {
            props.store(writer, "Bulletin editable text configuration (imported)");
        }
        Files.move(temp.toPath(), file.toPath(), StandardCopyOption.REPLACE_EXISTING);
    }

    private static void backup(File file, String stamp) throws IOException {
        if (file.isFile()) {
            File copy = new File(file.getParentFile(), file.getName() + ".bak-" + stamp);
            Files.copy(file.toPath(), copy.toPath(), StandardCopyOption.REPLACE_EXISTING);
        }
    }

    private static void ensureParent(File file) throws IOException {
        File parent = file.getAbsoluteFile().getParentFile();
        if (parent != null) {
            Files.createDirectories(parent.toPath());
        }
    }
}
