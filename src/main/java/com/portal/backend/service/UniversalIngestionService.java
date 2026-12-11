package com.portal.backend.service;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.*;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.*;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.time.DayOfWeek;
import java.time.Duration;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

@Service
public class UniversalIngestionService {

    @Autowired(required = false)
    private OcrExtractorService ocrExtractorService;

    public String extractUniversalText(MultipartFile file) throws Exception {
        if (file == null || file.isEmpty()) return "";
        return extractFromBytesAndName(file.getOriginalFilename(), file.getBytes(), file);
    }

    public String extractFromBytesAndName(String name, byte[] bytes, MultipartFile originalMultipart) {
        String lower = (name == null ? "" : name).toLowerCase(Locale.ROOT);
        try {
            if (lower.endsWith(".pdf")) {
                try (PDDocument doc = Loader.loadPDF(bytes)) {
                    PDFTextStripper stripper = new PDFTextStripper();
                    StringBuilder sb = new StringBuilder();
                    int pages = doc.getNumberOfPages();
                    for (int p = 1; p <= pages; p++) {
                        stripper.setStartPage(p);
                        stripper.setEndPage(p);
                        String txt = stripper.getText(doc);
                        sb.append("=== PAGE ").append(p).append(" ===\n").append(txt == null ? "" : txt).append("\n\n");
                    }
                    String result = sb.toString().trim();
                    if (result.replaceAll("=== PAGE \\d+ ===", "").trim().isEmpty() && ocrExtractorService != null && originalMultipart != null) {
                        return ocrExtractorService.extractTextFromImageOrPdf(originalMultipart);
                    }
                    return result;
                }
            }
            if (lower.endsWith(".docx")) {
                try (XWPFDocument doc = new XWPFDocument(new ByteArrayInputStream(bytes))) {
                    StringBuilder sb = new StringBuilder();
                    for (XWPFParagraph p : doc.getParagraphs()) {
                        if (!p.getText().isBlank()) sb.append(p.getText()).append("\n");
                    }
                    for (XWPFTable tbl : doc.getTables()) {
                        for (XWPFTableRow row : tbl.getRows()) {
                            List<String> cells = new ArrayList<>();
                            for (XWPFTableCell cell : row.getTableCells()) {
                                if (!cell.getText().isBlank()) cells.add(cell.getText().trim());
                            }
                            if (!cells.isEmpty()) sb.append(String.join(" | ", cells)).append("\n");
                        }
                    }
                    return sb.toString();
                }
            }
            if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
                try (Workbook wb = new XSSFWorkbook(new ByteArrayInputStream(bytes))) {
                    StringBuilder sb = new StringBuilder();
                    DataFormatter fmt = new DataFormatter();
                    for (int i = 0; i < wb.getNumberOfSheets(); i++) {
                        Sheet sheet = wb.getSheetAt(i);
                        sb.append("=== PAGE ").append(i + 1).append(" ===\nSheet: ").append(sheet.getSheetName()).append("\n");
                        for (Row row : sheet) {
                            List<String> vals = new ArrayList<>();
                            for (Cell c : row) {
                                String v = fmt.formatCellValue(c).trim();
                                if (!v.isEmpty()) vals.add(v);
                            }
                            if (!vals.isEmpty()) sb.append(String.join(" | ", vals)).append("\n");
                        }
                        sb.append("\n");
                    }
                    return sb.toString();
                }
            }
            if (lower.endsWith(".jpg") || lower.endsWith(".jpeg") || lower.endsWith(".png") || lower.endsWith(".tif") || lower.endsWith(".tiff") || lower.endsWith(".bmp") || lower.endsWith(".webp")) {
                if (ocrExtractorService != null && originalMultipart != null) {
                    return ocrExtractorService.extractTextFromImageOrPdf(originalMultipart);
                }
                return "Image Calendar File: " + name;
            }
            if (lower.endsWith(".zip")) {
                StringBuilder sb = new StringBuilder();
                int idx = 1;
                try (ZipInputStream zis = new ZipInputStream(new ByteArrayInputStream(bytes))) {
                    ZipEntry entry;
                    while ((entry = zis.getNextEntry()) != null) {
                        if (entry.isDirectory() || entry.getName().startsWith("__MACOSX")) continue;
                        byte[] innerBytes = zis.readAllBytes();
                        String innerText = extractFromBytesAndName(entry.getName(), innerBytes, null);
                        sb.append("=== PAGE ").append(idx++).append(" (").append(entry.getName()).append(") ===\n").append(innerText).append("\n\n");
                    }
                }
                return sb.toString();
            }
            return new String(bytes, StandardCharsets.UTF_8);
        } catch (Exception e) {
            return "File: " + name;
        }
    }

    public String fetchGoogleDriveOrSheetText(String url) {
        if (url == null || url.isBlank()) return "";
        try {
            String exportUrl = null;
            Matcher mSheet = Pattern.compile("docs\\.google\\.com/spreadsheets/d/([a-zA-Z0-9_-]+)").matcher(url);
            Matcher mDoc = Pattern.compile("docs\\.google\\.com/document/d/([a-zA-Z0-9_-]+)").matcher(url);
            Matcher mFile = Pattern.compile("drive\\.google\\.com/file/d/([a-zA-Z0-9_-]+)").matcher(url);
            if (mSheet.find()) exportUrl = "https://docs.google.com/spreadsheets/d/" + mSheet.group(1) + "/export?format=csv";
            else if (mDoc.find()) exportUrl = "https://docs.google.com/document/d/" + mDoc.group(1) + "/export?format=txt";
            else if (mFile.find()) exportUrl = "https://drive.google.com/uc?export=download&id=" + mFile.group(1);

            if (exportUrl != null) {
                HttpClient client = HttpClient.newBuilder().followRedirects(HttpClient.Redirect.NORMAL).connectTimeout(Duration.ofSeconds(8)).build();
                HttpRequest req = HttpRequest.newBuilder().uri(URI.create(exportUrl)).timeout(Duration.ofSeconds(10)).GET().build();
                HttpResponse<String> resp = client.send(req, HttpResponse.BodyHandlers.ofString());
                if (resp.statusCode() == 200 && !resp.body().toLowerCase(Locale.ROOT).startsWith("<!doctype html")) {
                    return resp.body().substring(0, Math.min(resp.body().length(), 20000));
                }
            }
        } catch (Exception ignored) {}
        return "";
    }

    public List<String> detectPrograms(String text) {
        List<String> found = new ArrayList<>();
        Map<String, String> patterns = new LinkedHashMap<>();
        patterns.put("\\bM\\.?\\s*B\\.?\\s*A\\.?\\b|\\bMaster of Business Administration\\b", "MBA");
        patterns.put("\\bM\\.?\\s*C\\.?\\s*A\\.?\\b|\\bMaster of Computer Applications\\b", "MCA");
        patterns.put("\\bB\\.?\\s*B\\.?\\s*A\\.?\\b|\\bBachelor of Business Administration\\b", "BBA");
        patterns.put("\\bB\\.?\\s*C\\.?\\s*A\\.?\\b|\\bBachelor of Computer Applications\\b", "BCA");
        patterns.put("\\bM\\.?\\s*Com\\.?\\b|\\bMaster of Commerce\\b", "M.Com");
        patterns.put("\\bB\\.?\\s*Com\\.?\\b|\\bBachelor of Commerce\\b", "B.Com");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*(?:\\(?JMC\\)?|Journalism)", "MA JMC");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*Mass\\s*Comm", "MA Mass Comm");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*English\\b", "MA English");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*Economics\\b", "MA Economics");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*Sociology\\b", "MA Sociology");
        patterns.put("\\bM\\.?\\s*A\\.?\\s*Political\\s*Science\\b", "MA Political Science");
        patterns.put("\\bB\\.?\\s*A\\.?\\s*English\\b", "BA English");
        patterns.put("\\bB\\.?\\s*A\\.?\\s*Economics\\b", "BA Economics");
        patterns.put("\\bM\\.?\\s*Sc\\.?\\s*(?:Mathematics|Maths)\\b", "M.Sc Mathematics");
        patterns.put("\\bM\\.?\\s*Sc\\.?\\s*Geography\\b", "M.Sc Geography");
        patterns.put("\\bB\\.?\\s*Sc\\.?\\b|\\bBachelor of Science\\b", "B.Sc");
        patterns.put("\\bB\\.?\\s*A\\.?\\b|\\bBachelor of Arts\\b", "BA");
        patterns.put("\\bP\\.?\\s*G\\.?\\s*D\\.?\\s*M\\.?\\b", "PGDM");
        patterns.put("\\bExecutive\\s+MBA\\b", "Executive MBA");

        for (Map.Entry<String, String> entry : patterns.entrySet()) {
            if (Pattern.compile(entry.getKey(), Pattern.CASE_INSENSITIVE).matcher(text == null ? "" : text).find()) {
                if ("BA".equals(entry.getValue()) && (found.contains("BA English") || found.contains("BA Economics"))) continue;
                if (!found.contains(entry.getValue())) found.add(entry.getValue());
            }
        }
        return found.isEmpty() ? List.of("MBA") : found;
    }

    public String computeAcademicSession(String batchLabel, String semLabel) {
        Matcher mb = Pattern.compile("^(Jan|July)\\s+(202\\d)$", Pattern.CASE_INSENSITIVE).matcher(batchLabel.trim());
        if (!mb.find()) return batchLabel + " Session";
        String mon = mb.group(1).substring(0, 1).toUpperCase() + mb.group(1).substring(1).toLowerCase();
        int baseYr = Integer.parseInt(mb.group(2));
        Matcher ms = Pattern.compile("(\\d+)").matcher(semLabel == null ? "1" : semLabel);
        int semNum = ms.find() ? Integer.parseInt(ms.group(1)) : 1;
        int effYr = baseYr + ((semNum - 1) / 2);
        return "Jan".equalsIgnoreCase(mon) ? ("Jan " + effYr + " – June " + effYr) : ("July " + effYr + " – June " + (effYr + 1));
    }

    public LocalDate addWorkingDays(LocalDate start, int workingDays) {
        LocalDate curr = start;
        int added = 0;
        while (added < workingDays) {
            curr = curr.plusDays(1);
            if (curr.getDayOfWeek() != DayOfWeek.SATURDAY && curr.getDayOfWeek() != DayOfWeek.SUNDAY) {
                added++;
            }
        }
        return curr;
    }

    public List> buildProvisionalYtbpRows(String university, String intakeBatch, String program) {
        Matcher ym = Pattern.compile("(202\\d)").matcher(intakeBatch);
        int yr = ym.find() ? Integer.parseInt(ym.group(1)) : 2026;
        boolean isJan = intakeBatch.trim().toLowerCase(Locale.ROOT).startsWith("jan");
        LocalDate anchor = isJan ? LocalDate.of(yr, 1, 15) : LocalDate.of(yr, 7, 15);
        String session = isJan ? ("Jan " + yr + " – June " + yr) : ("July " + yr + " – June " + (yr + 1));
        DateTimeFormatter fmt = DateTimeFormatter.ofPattern("dd MMM yyyy");

        Object[][] templates = {
            {"LMS Operations", "Orientation & Onboarding", "Provisional LMS Access & Orientation Readiness (YTBP)", 0, 7},
            {"Online Session Dept", "Live Online Sessions / PCP", "Provisional Bridge / Foundation Live Sessions (YTBP)", 10, 75},
            {"LMS Operations", "Internal Marks / CIA / Assignments", "Provisional CIA / Assignment Portal Readiness (YTBP)", 60, 95},
            {"Exam Department", "Term-End Examinations", "Provisional Term-End Exam & Hall Ticket Readiness (YTBP)", 110, 135}
        };

        List> rows = new ArrayList<>();
        for (Object[] tpl : templates) {
            LocalDate s = anchor.plusDays((int) tpl[3]);
            LocalDate e = anchor.plusDays((int) tpl[4]);
            Map<String, Object> m = new LinkedHashMap<>();
            m.put("university", university);
            m.put("admissionBatch", intakeBatch);
            m.put("academicSession", session);
            m.put("program", program);
            m.put("semester", "Sem 1");
            m.put("department", tpl[0]);
            m.put("category", tpl[1]);
            m.put("title", tpl[2]);
            m.put("startDate", s.toString());
            m.put("endDate", e.toString());
            m.put("displayDate", "Provisional: " + s.format(fmt) + " – " + e.format(fmt) + " (YTBP)");
            m.put("status", "YTBP");
            m.put("owner", tpl[0] + " Manager");
            m.put("notes", "Provisional baseline generated while awaiting official university calendar via Alliance Partner.");
            rows.add(m);
        }
        return rows;
    }
}