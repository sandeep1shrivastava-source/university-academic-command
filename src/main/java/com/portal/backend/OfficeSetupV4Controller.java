package com.portal.backend;

import com.portal.backend.model.NotificationRule;
import com.portal.backend.repository.NotificationRuleRepository;
import jakarta.annotation.PostConstruct;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.*;

import java.util.*;
import java.util.concurrent.CopyOnWriteArrayList;

@RestController
@RequestMapping("/api/v4/office")
@CrossOrigin(origins = "*")
public class OfficeSetupV4Controller {

    @Autowired private UniversityRepo uniRepo;
    @Autowired private NotificationRuleRepository notifRepo;

    private final List<Map<String, Object>> departments = new CopyOnWriteArrayList<>();
    private final List<Map<String, Object>> ccBank = new CopyOnWriteArrayList<>();

    @PostConstruct
    public void initV4Defaults() {
        boolean hasCutn = uniRepo.findAll().stream()
                .anyMatch(u -> u.name != null && (u.name.contains("Tamil Nadu") || u.name.contains("CUTN")));
        if (!hasCutn) {
            University cutn = new University();
            cutn.name = "Central University of Tamil Nadu (CUTN)";
            uniRepo.save(cutn);
        }

        if (departments.isEmpty()) {
            departments.add(new LinkedHashMap<>(Map.of(
                    "id", "dept-1",
                    "name", "LMS Operations",
                    "leadName", "LMS Operations Lead",
                    "designation", "Senior Manager - LMS",
                    "email", "lms.ops@upgrad.com",
                    "ccEmails", List.of("sandeep.shrivastava@upgrad.com", "academic.ops@upgrad.com")
            )));
            departments.add(new LinkedHashMap<>(Map.of(
                    "id", "dept-2",
                    "name", "Online Session Dept",
                    "leadName", "Academic Delivery Lead",
                    "designation", "Program Manager - Live Sessions",
                    "email", "sessions.ops@upgrad.com",
                    "ccEmails", List.of("sandeep.shrivastava@upgrad.com", "academic.ops@upgrad.com")
            )));
            departments.add(new LinkedHashMap<>(Map.of(
                    "id", "dept-3",
                    "name", "Exam Department",
                    "leadName", "Assessment & Exam Lead",
                    "designation", "Manager - Examinations",
                    "email", "exam.ops@upgrad.com",
                    "ccEmails", List.of("sandeep.shrivastava@upgrad.com", "academic.ops@upgrad.com")
            )));
        }

        if (ccBank.isEmpty()) {
            ccBank.add(new LinkedHashMap<>(Map.of(
                    "id", "cc-1",
                    "name", "Dr. Sandeep Shrivastava",
                    "designation", "Associate Director",
                    "email", "sandeep.shrivastava@upgrad.com"
            )));
            ccBank.add(new LinkedHashMap<>(Map.of(
                    "id", "cc-2",
                    "name", "Academic Operations Desk",
                    "designation", "Central Governance PMO",
                    "email", "academic.ops@upgrad.com"
            )));
        }
    }

    @GetMapping("/health") public Map<String, String> health() { return Map.of("status", "UP", "portal", "Academic Operations"); }

    @GetMapping("/config")
    public Map<String, Object> getOfficeConfig() {
        return Map.of(
                "portalTitle", "Academic Operations",
                "directorName", "Dr. Sandeep Shrivastava",
                "directorRole", "Associate Director",
                "departments", departments,
                "ccBank", ccBank
        );
    }

    @PostMapping("/departments")
    public List<Map<String, Object>> saveDepartments(@RequestBody List<Map<String, Object>> updated) {
        departments.clear();
        for (Map<String, Object> d : updated) {
            Map<String, Object> row = new LinkedHashMap<>(d);
            row.putIfAbsent("id", "dept-" + UUID.randomUUID().toString().substring(0, 6));
            departments.add(row);

            String deptName = String.valueOf(row.getOrDefault("name", "General"));
            Object ccObj = row.get("ccEmails");
            if (ccObj instanceof List<?> list) {
                String ccCsv = String.join(", ", list.stream().map(String::valueOf).toList());
                notifRepo.findById(deptName).ifPresent(rule -> {
                    rule.setCcEmails(ccCsv);
                    notifRepo.save(rule);
                });
            }
        }
        return departments;
    }

    @PostMapping("/cc-bank")
    public List<Map<String, Object>> saveCcBank(@RequestBody List<Map<String, Object>> updated) {
        ccBank.clear();
        for (Map<String, Object> item : updated) {
            Map<String, Object> row = new LinkedHashMap<>(item);
            row.putIfAbsent("id", "cc-" + UUID.randomUUID().toString().substring(0, 6));
            ccBank.add(row);
        }
        return ccBank;
    }
}