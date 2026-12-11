package com.portal.backend;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.time.Instant;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class CalendarExtractionService {

    public String extractTextFromFile(MultipartFile file) throws Exception {
        if (file == null || file.isEmpty()) {
            return "";
        }
        String name = Optional.ofNullable(file.getOriginalFilename()).orElse("").toLowerCase();

        if (name.endsWith(".pdf")) {
            try (PDDocument doc = Loader.loadPDF(file.getBytes())) {
                PDFTextStripper stripper = new PDFTextStripper();
                return stripper.getText(doc);
            }
        }

        if (name.endsWith(".docx")) {
            try (InputStream is = file.getInputStream(); XWPFDocument doc = new XWPFDocument(is)) {
                StringBuilder sb = new StringBuilder();
                for (XWPFParagraph p : doc.getParagraphs()) {
                    if (!p.getText().isBlank()) {
                        sb.append(p.getText()).append("\n");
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
                            if (!val.isEmpty()) {
                                cells.add(val);
                            }
                        }
                        if (!cells.isEmpty()) {
                            sb.append(String.join(" | ", cells)).append("\n");
                        }
                    }
                }
                return sb.toString();
            }
        }

        return new String(file.getBytes(), StandardCharsets.UTF_8);
    }

    public List parseMilestones(String combinedText, String universityInput, String batch, String semester) {
        String lower = combinedText.toLowerCase();
        String detectedUni = (universityInput != null && !universityInput.isBlank()) ? universityInput.trim() : detectUniversity(lower);
        String detectedProg = detectPrimaryProgram(combinedText);

        String regex = "(\\d{1,2}(?:st|nd|rd|th)?\\s+[A-Za-z]+\\s+\\d{4}|[A-Za-z]+\\s+\\d{4})";
        Pattern datePattern = Pattern.compile(regex, Pattern.CASE_INSENSITIVE);

        List results = new ArrayList();
        long ts = Instant.now().getEpochSecond();
        String[] lines = combinedText.split("\\r?\\n");

        for (int i = 0; i < lines.length; i++) {
            String line = lines[i].trim();
            if (line.length() < 4) {
                continue;
            }
            String lLow = line.toLowerCase();

            String dept = null;
            String category = null;
            if (containsAny(lLow, "orientation", "induction", "commencement", "lms access")) {
                dept = "LMS Operations";
                category = "Orientation & Onboarding";
            } else if (containsAny(lLow, "live", "pcp", "academic classes", "discussion forum")) {
                dept = "Online Session Dept";
                category = "Live Online Sessions / PCP";
            } else if (containsAny(lLow, "assignment", "cia", "internal", "continuous assessment")) {
                dept = "LMS Operations";
                category = "Internal Marks / CIA / Assignments";
            } else if (containsAny(lLow, "term end", "online exam", "semester end", "mock")) {
                dept = "Exam Department";
                category = "Term-End Examinations";
            } else if (containsAny(lLow, "result", "declaration", "progression")) {
                dept = "Exam Department";
                category = "Results & Progression";
            }

            if (dept != null) {
                Matcher m = datePattern.matcher(line);
                String displayDate = m.find() ? m.group(1) : "Extracted from Schedule";
                String cleanTitle = datePattern.matcher(line).replaceAll("").replaceAll("[|:\\t]+", " ").trim();

                if (cleanTitle.length() >= 5) {
                    Map item = new LinkedHashMap();
                    item.put("id", "java-ext-" + ts + "-" + i);
                    item.put("university", detectedUni);
                    item.put("admissionBatch", batch.isBlank() ? "July 2026" : batch);
                    item.put("semester", semester.isBlank() ? "Sem 1" : semester);
                    item.put("program", detectedProg);
                    item.put("department", dept);
                    item.put("category", category);
                    item.put("title", cleanTitle);
                    item.put("displayDate", displayDate);
                    item.put("status", "Planned");
                    results.add(item);
                }
            }
        }
        return results;
    }

    private String detectUniversity(String lower) {
        if (lower.contains("kurukshetra") || lower.contains("kuk")) return "Kurukshetra University (CDOE)";
        if (lower.contains("venkateswara") || lower.contains("svu")) return "Sri Venkateswara University (CDOE), Tirupati";
        if (lower.contains("patil") || lower.contains("dypu")) return "D.Y. Patil Deemed to be University, Navi Mumbai";
        if (lower.contains("jain")) return "Jain (Deemed-to-be University), Bengaluru";
        return "Unassigned University";
    }

    private String detectPrimaryProgram(String text) {
        if (Pattern.compile("\\bM\\.?B\\.?A\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "MBA";
        if (Pattern.compile("\\bM\\.?C\\.?A\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "MCA";
        if (Pattern.compile("\\bB\\.?Com\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "B.Com";
        if (Pattern.compile("\\bM\\.?Com\\b", Pattern.CASE_INSENSITIVE).matcher(text).find()) return "M.Com";
        return "MBA";
    }

    private boolean containsAny(String target, String... keywords) {
        for (String kw : keywords) {
            if (target.contains(kw)) return true;
        }
        return false;
    }
}