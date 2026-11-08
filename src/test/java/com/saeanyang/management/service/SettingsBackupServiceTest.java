package com.saeanyang.management.service;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;

import static org.junit.jupiter.api.Assertions.*;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.when;

class SettingsBackupServiceTest {

    @TempDir
    Path tempDir;

    @Test
    void exportedSettingsCanBeImportedOnAnotherComputer() throws IOException {
        // 내보내는 컴퓨터
        File textA = tempDir.resolve("a/text-config.properties").toFile();
        File prayerA = tempDir.resolve("a/representative-prayer.json").toFile();
        Files.createDirectories(textA.getParentFile().toPath());
        Files.writeString(textA.toPath(), "__path_excelPath=C\\:\\\\교회\\\\명단.xlsx\nheadPastor=김목사\n", StandardCharsets.UTF_8);
        Files.writeString(prayerA.toPath(), "{\"swaps\":[],\"nameOverrides\":{\"홍길동\":\"홍길순\"}}", StandardCharsets.UTF_8);
        String exported = service(textA, prayerA).exportSettings();

        // 불러오는 컴퓨터 (기존 설정이 있음)
        File textB = tempDir.resolve("b/text-config.properties").toFile();
        File prayerB = tempDir.resolve("b/representative-prayer.json").toFile();
        Files.createDirectories(textB.getParentFile().toPath());
        Files.writeString(textB.toPath(), "headPastor=예전값\n", StandardCharsets.UTF_8);

        SettingsBackupService.ImportResult result = service(textB, prayerB).importSettings(exported);

        assertEquals(2, result.textEntries());
        assertTrue(result.representativePrayerImported());
        String text = Files.readString(textB.toPath(), StandardCharsets.UTF_8);
        assertTrue(text.contains("김목사"), text);
        assertTrue(Files.readString(prayerB.toPath(), StandardCharsets.UTF_8).contains("홍길순"));

        File[] backups = textB.getParentFile().listFiles((d, n) -> n.startsWith("text-config.properties.bak-"));
        assertNotNull(backups);
        assertEquals(1, backups.length, "바꾸기 전 설정은 백업으로 남아야 한다");
        assertTrue(Files.readString(backups[0].toPath(), StandardCharsets.UTF_8).contains("예전값"));
    }

    @Test
    void rejectsFilesNotExportedByThisProgram() {
        SettingsBackupService service = service(tempDir.resolve("t.properties").toFile(), tempDir.resolve("p.json").toFile());
        assertThrows(IllegalArgumentException.class, () -> service.importSettings("{\"hello\":1}"));
        assertThrows(IllegalArgumentException.class, () -> service.importSettings("엑셀 아님"));
    }

    private static SettingsBackupService service(File textFile, File prayerFile) {
        TextConfigService text = mock(TextConfigService.class);
        when(text.getConfigFile()).thenReturn(textFile);
        RepresentativePrayerService prayer = mock(RepresentativePrayerService.class);
        when(prayer.getConfigFile()).thenReturn(prayerFile);
        return new SettingsBackupService(text, prayer);
    }
}
