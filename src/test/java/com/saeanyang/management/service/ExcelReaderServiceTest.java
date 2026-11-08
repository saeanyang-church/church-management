package com.saeanyang.management.service;

import com.saeanyang.management.model.AttendanceMember;
import com.saeanyang.management.model.CellGroup;
import com.saeanyang.management.model.Person;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.time.YearMonth;
import java.util.List;

import static org.junit.jupiter.api.Assertions.*;

class ExcelReaderServiceTest {

    private final ExcelReaderService service = new ExcelReaderService();

    @TempDir
    Path tempDir;

    /**
     * 엑셀 형식은 맞는데 값이 틀어지던 경우를 한 파일에 모았다.
     * - 맨 윗줄에 제목이 있고 머리글은 둘째 줄
     * - 이름이 수식(="김"&"철수")
     * - 전화번호가 숫자로 저장되어 맨 앞 0이 빠짐
     * - 생일이 날짜 서식 셀
     */
    @Test
    void readsFormulaPhoneAndDateCellsWhenHeaderIsNotFirstRow() throws IOException {
        Path file = tempDir.resolve("명단.xlsx");
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            Sheet sheet = wb.createSheet("26년명단");
            sheet.createRow(0).createCell(0).setCellValue("2026 청년부 명단");

            Row header = sheet.createRow(1);
            String[] headers = {"이름", "셀", "연락처", "생일", "상태", "직분"};
            for (int i = 0; i < headers.length; i++) header.createCell(i).setCellValue(headers[i]);

            CellStyle dateStyle = wb.createCellStyle();
            dateStyle.setDataFormat(wb.getCreationHelper().createDataFormat().getFormat("yyyy-mm-dd"));

            Row row = sheet.createRow(2);
            Cell name = row.createCell(0);
            name.setCellFormula("\"김\"&\"철수\"");
            row.createCell(1).setCellValue("1셀");
            row.createCell(2).setCellValue(1012345678d);
            Cell birthday = row.createCell(3);
            birthday.setCellValue(LocalDate.of(1999, 3, 7));
            birthday.setCellStyle(dateStyle);

            wb.getCreationHelper().createFormulaEvaluator().evaluateAll();
            try (OutputStream out = Files.newOutputStream(file)) {
                wb.write(out);
            }
        }

        List<CellGroup> groups = service.readAttendanceData(file.toString(), YearMonth.of(2026, 3));

        assertEquals(1, groups.size());
        AttendanceMember member = groups.get(0).getMembers().get(0);
        assertEquals("김철수", member.getName());
        assertEquals("01012345678", member.getPhone());
        assertEquals("3.7", member.getBirthday());
    }

    @Test
    void reportsMissingFileWithPathInsteadOfCrashing() {
        IOException e = assertThrows(IOException.class,
                () -> service.readAttendanceData(tempDir.resolve("없는파일.xlsx").toString(), YearMonth.now()));
        assertTrue(e.getMessage().contains("찾을 수 없습니다"));
    }

    @Test
    void reportsBlankPathAsNotConfigured() {
        IOException e = assertThrows(IOException.class, () -> service.readAttendanceData("  ", YearMonth.now()));
        assertTrue(e.getMessage().contains("설정되지 않았습니다"));
    }

    @Test
    void reportsNonExcelFileAsFormatError() throws IOException {
        Path file = tempDir.resolve("가짜.xlsx");
        Files.writeString(file, "엑셀이 아닌 파일");
        IOException e = assertThrows(IOException.class, () -> service.readAttendanceData(file.toString(), YearMonth.now()));
        assertTrue(e.getMessage().contains("가짜.xlsx"));
    }

    @Test
    void findsBirthdaysInWeekThatCrossesNewYear() {
        Person person = new Person();
        person.setName("박새해");
        person.setBirthday("1.2");

        List<String> birthdays = service.getWeekBirthdays(List.of(person), LocalDate.of(2025, 12, 28));

        assertEquals(List.of("박새해(2일)"), birthdays);
    }

    @Test
    void readsPlainNumberBirthdaysAsMonthDay() throws IOException {
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            Row row = wb.createSheet().createRow(0);
            row.createCell(0).setCellValue(1231);
            row.createCell(1).setCellValue(19990115);
            row.createCell(2).setCellValue(990307);
            row.createCell(3).setCellValue(5000);

            assertEquals("12.31", service.getBirthdayValue(row, 0));
            assertEquals("1.15", service.getBirthdayValue(row, 1));
            assertEquals("3.7", service.getBirthdayValue(row, 2));
            assertEquals("", service.getBirthdayValue(row, 3));
        }
    }

    @Test
    void readsKoreanMonthDayText() throws IOException {
        try (XSSFWorkbook wb = new XSSFWorkbook()) {
            Row row = wb.createSheet().createRow(0);
            row.createCell(0).setCellValue("5월 9일");
            assertEquals("5.9", service.getBirthdayValue(row, 0));
        }
    }

    @Test
    void keepsLandlinesAndFormattedPhonesAsIs() {
        assertEquals("010-1234-5678", ExcelReaderService.normalizePhone("010-1234-5678"));
        assertEquals("0314725670", ExcelReaderService.normalizePhone("0314725670"));
        assertEquals("01012345678", ExcelReaderService.normalizePhone("1012345678"));
    }
}
