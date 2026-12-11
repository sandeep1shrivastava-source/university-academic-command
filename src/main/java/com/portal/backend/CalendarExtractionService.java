package com.portal.backend;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xwpf.usermodel.*;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.time.Instant;
import java.time.LocalDate;
import java.time.YearMonth;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class CalendarExtractionService {

    public String extractTextFromFile(MultipartFile file) throws Exception {
        if (file == null || file.isEmpty()) return "";
        String name = Optional.ofNullable(file.getOriginalFilename()).orElse("").toLowerCase();

        if (name.endsWith(".pdf")) {
            try (PDDocument doc = Loader.loadPDF(file.getBytes())) {
                return new PDFTextStripper().getText(doc);
            }
        }

        if (name.endsWith(".docx")) {
            try (InputStream is = file.getInputStream(); XWPFDocument doc = new XWPFDocument(is)) {
                StringBuilder sb = new StringBuilder();
                for (XWPFParagraph p : doc.getParagraphs()) {
                    if (!p.getText().isBlank()) sb.append(p.getText().trim()).append("\n");
                }
                for (XWPFTable tbl : doc.getTables()) {
                    for (XWPFTableRow row : tbl.getRows()) {
                        List<String> cells = new ArrayList<>();
                        for (XWPFTableCell cell : row.getTableCells()) {
                            String txt = cell.getText() == null ? "" : cell.getText().replaceAll("\\s+", " ").trim();
                            if (!txt.isEmpty() && (cells.isEmpty() || !cells.get(cells.size() - 1).equalsIgnoreCase(txt))) {
                                cells.add(txt);
                            }
                        }
                        if (!cells.isEmpty()) sb.append(String.join(" | ", cells)).append("\n");
                    }
                }
                return sb.toString();
            }
        }

        if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
            try (InputStream is = file.getInputStream(); Workbook wb = WorkbookFactory.create(is)) {
                StringBuilder sb = new StringBuilder();
                DataFormatter fmt = new DataFormatter();
                for (Sheet sheet : wb) {
                    for (Row row : sheet) {
                        List<String> cells = new ArrayList<>();
                        for (Cell cell : row) {
                            String val = fmt.formatCellValue(cell).trim();
                            if (!val.isEmpty()) cells.add(val);
                        }
                        if (!cells.isEmpty()) sb.append(String.join(" | ", cells)).append("\n");
                    }
                }
                return sb.toString();
            }
        }

        return new String(file.getBytes(), StandardCharsets.UTF_8);
    }

    public List<Map<String, Object>> parseMilestones(String combinedText, String universityInput, String batch, String semester) {
        String safeText = combinedText == null ? "" : combinedText;
        String lower = safeText.toLowerCase();
        String effectiveBatch = (batch == null || batch.isBlank()) ? "July 2026" : batch.trim();
        String effectiveSem = (semester == null || semester.isBlank()) ? "Sem 1" : semester.trim();
        String detectedUni = (universityInput != null && !universityInput.isBlank() && !universityInput.startsWith("Auto-Detect"))
                ? universityInput.trim() : detectUniversity(lower);
        String detectedProg = detectPrimaryProgram(safeText);

        Matcher ym = Pattern.compile("(202\\\\d)").matcher(effectiveBatch);
        int baseYear = ym.find() ? Integer.parseInt(ym.group(1)) : 2026;
        boolean isJulyIntake = !effectiveBatch.toLowerCase().startsWith("jan");

        String dateRegex = "(\\\\d{1,2}(?:st|nd|rd|th)?\\\\s+[A-Za-z]+(?:\\\\s+\\\\d{4})?|(?:last|first|1st|2nd|3rd|4th)\\\\s+week\\\\s+of\\\\s+[A-Za-z]+|[A-Za-z]+\\\\s*(?:to|-|–)\\\\s*[A-Za-z]+(?:\\\\s+\\\\d{4})?|immediate\\\\s+upon\\\\s+admission|[A-Za-z]+\\\\s+\\\\d{4}|\\\\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\\\\b)";
        Pattern datePattern = Pattern.compile(dateRegex, Pattern.CASE_INSENSITIVE);

        List<Map<String, Object>> results = new ArrayList<>();
        long ts = Instant.now().getEpochSecond();
        String[] lines = safeText.split("\\\\r?\\\\n");

        for (int i = 0; i < lines.length; i++) {
            String line = lines[i].trim();
            if (line.length() < 4) continue;
            String lLow = line.toLowerCase();
            if (lLow.startsWith("academic calendar") || lLow.startsWith("online degree") || lLow.startsWith("*") || lLow.contains("tentative in nature")) {
                continue;
            }

            String[] parts = line.split("\\\\s*\\\\|\\\\s*");
            String rawTitle = parts[0].trim();
            String rawDate = parts.length > 1 ? parts[1].trim() : "";

            String dept = null;
            String category = null;
            if (containsAny(lLow, "orientation", "induction", "commencement", "lms", "access to lms", "onboarding")) {
                dept = "LMS Operations";
                category = "Orientation & Onboarding";
            } else if (containsAny(lLow, "live", "pcp", "academic classes", "discussion forum", "session")) {
                dept = "Online Session Dept";
                category = "Live Online Sessions / PCP";
            } else if (containsAny(lLow, "assignment", "cia", "internal", "continuous assessment", "quiz")) {
                dept = "LMS Operations";
                category = "Internal Marks / CIA / Assignments";
            } else if (containsAny(lLow, "exam", "hall ticket", "notification", "term end", "mock", "fee")) {
                dept = "Exam Department";
                category = "Term-End Examinations";
            } else if (containsAny(lLow, "result", "declaration", "progression", "marksheet")) {
                dept = "Exam Department";
                category = "Results & Progression";
            } else if (parts.length >= 2 && rawTitle.length() >= 4 && rawDate.length() >= 3) {
                dept = "LMS Operations";
                category = "General Academic Milestone";
            }

            if (dept != null) {
                String displayDate = rawDate;
                String cleanTitle = rawTitle;
                if (displayDate.isEmpty()) {
                    Matcher m = datePattern.matcher(line);
                    displayDate = m.find() ? m.group(1).trim() : "Scheduled";
                    cleanTitle = datePattern.matcher(line).replaceAll("").replaceAll("[|:\\t]+", " ").trim();
                }

                if (cleanTitle.length() >= 4) {
                    LocalDate[] range = resolveDateRange(displayDate, baseYear, isJulyIntake);
                    Map<String, Object> item = new LinkedHashMap<>();
                    item.put("id", "java-ext-" + ts + "-" + i);
                    item.put("university", detectedUni);
                    item.put("admissionBatch", effectiveBatch);
                    item.put("semester", effectiveSem);
                    item.put("program", detectedProg);
                    item.put("department", dept);
                    item.put("category", category);
                    item.put("title", cleanTitle);
                    item.put("startDate", range[0].toString());
                    item.put("endDate", range[1].toString());
                    item.put("displayDate", displayDate);
                    item.put("status", "Planned");
                    results.add(item);
                }
            }
        }
        return results;
    }

    private LocalDate[] resolveDateRange(String raw, int baseYear, boolean isJulyIntake) {
        String s = raw == null ? "" : raw.toLowerCase().trim();
        if (s.contains("immediate")) {
            LocalDate d = isJulyIntake ? LocalDate.of(baseYear, 7, 15) : LocalDate.of(baseYear, 1, 15);
            return new LocalDate[]{d, d.plusDays(7)};
        }

        Map<String, Integer> months = new LinkedHashMap<>();
        months.put("jan", 1); months.put("feb", 2); months.put("mar", 3); months.put("apr", 4);
        months.put("may", 5); months.put("jun", 6); months.put("jul", 7); months.put("aug", 8);
        months.put("sep", 9); months.put("oct", 10); months.put("nov", 11); months.put("dec", 12);

        List<Integer> foundMonths = new ArrayList<>();
        Matcher mm = Pattern.compile("\\\\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\\\\b").matcher(s);
        while (mm.find()) {
            foundMonths.add(months.get(mm.group(1)));
        }

        Matcher dm = Pattern.compile("\\\\b(\\\\d{1,2})(?:st|nd|rd|th)?\\\\b").matcher(s);
        Integer day = dm.find() ? Integer.parseInt(dm.group(1)) : null;

        if (!foundMonths.isEmpty()) {
            int m1 = foundMonths.get(0);
            int y1 = (isJulyIntake && m1 <= 6) ? (baseYear + 1) : baseYear;
            if (s.contains("last week")) {
                int lastDay = YearMonth.of(y1, m1).lengthOfMonth();
                return new LocalDate[]{LocalDate.of(y1, m1, Math.max(1, lastDay - 6)), LocalDate.of(y1, m1, lastDay)};
            }
            if (day != null && foundMonths.size() == 1) {
                int safeDay = Math.min(day, YearMonth.of(y1, m1).lengthOfMonth());
                LocalDate d = LocalDate.of(y1, m1, safeDay);
                return new LocalDate[]{d, d};
            }
            int m2 = foundMonths.size() > 1 ? foundMonths.get(1) : m1;
            int y2 = (isJulyIntake && m2 <= 6) ? (baseYear + 1) : baseYear;
            LocalDate start = LocalDate.of(y1, m1, 1);
            LocalDate end = LocalDate.of(y2, m2, YearMonth.of(y2, m2).lengthOfMonth());
            return new LocalDate[]{start, end};
        }

        LocalDate fallback = isJulyIntake ? LocalDate.of(baseYear, 7, 15) : LocalDate.of(baseYear, 1, 15);
        return new LocalDate[]{fallback, fallback.plusDays(15)};
    }

    private String detectUniversity(String lower) {
        if (lower.contains("tamil nadu") || lower.contains("cutn")) return "Central University of Tamil Nadu (CUTN)";
        if (lower.contains("kurukshetra") || lower.contains("kuk")) return "Kurukshetra University (CDOE)";
        if (lower.contains("venkateswara") || lower.contains("svu")) return "Sri Venkateswara University (CDOE), Tirupati";
        if (lower.contains("patil") || lower.contains("dypu")) return "D.Y. Patil Deemed to be University, Navi Mumbai";
        if (lower.contains("jain")) return "Jain (Deemed-to-be University), Bengaluru";
        return "Unassigned University";
    }

    private String detectPrimaryProgram(String text) {
        if (Pattern.compile("\\\\bM\\\\.?B\\\\.?A\\\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "MBA";
        if (Pattern.compile("\\\\bM\\\\.?C\\\\.?A\\\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "MCA";
        if (Pattern.compile("\\\\bB\\\\.?Com\\\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "B.Com";
        if (Pattern.compile("\\\\bM\\\\.?Com\\\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "M.Com";
        return "MBA";
    }

    private boolean containsAny(String target, String... keywords) {
        for (String kw : keywords) {
            if (target.contains(kw)) return true;
        }
        return false;
    }
}