package com.portal.backend;

import jakarta.annotation.PostConstruct;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.servlet.mvc.method.annotation.SseEmitter;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.concurrent.ConcurrentHashMap;

@RestController
@RequestMapping("/api/portal")
@CrossOrigin(origins = "*")
public class PortalController {

    private final CalendarExtractionService extractionService;
    private final EmailAndLiveService liveService;
    private final SlaAndReminderService slaService;
    private final UserRepo userRepo;
    private final UniversityRepo uniRepo;
    private final ActivityRepo activityRepo;
    private final DepositoryRepo depRepo;
    private final AuditRepo auditRepo;
    private final Map<String, String> otpCache = new ConcurrentHashMap<>();

    public PortalController(CalendarExtractionService extractionService, EmailAndLiveService liveService,
                            SlaAndReminderService slaService, UserRepo userRepo, UniversityRepo uniRepo,
                            ActivityRepo activityRepo, DepositoryRepo depRepo, AuditRepo auditRepo) {
        this.extractionService = extractionService;
        this.liveService = liveService;
        this.slaService = slaService;
        this.userRepo = userRepo;
        this.uniRepo = uniRepo;
        this.activityRepo = activityRepo;
        this.depRepo = depRepo;
        this.auditRepo = auditRepo;
    }

    @PostConstruct
    public void seedInitialData() {
        if (userRepo.findByEmailIgnoreCase("sandeep1.shrivastava@upgrad.com").isEmpty()) {
            saveUser("Sandeep Shrivastava", "sandeep1.shrivastava@upgrad.com", "ADMIN_PORTAL_MANAGER", "");
        }
        if (userRepo.count() <= 1) {
            saveUser("Dr. R. K. Sharma", "admin@university-ops.edu.in", "ADMIN_PORTAL_MANAGER", "");
            saveUser("Sneha Deshmukh", "lms.manager@university-ops.edu.in", "LMS_MANAGER", "sandeep1.shrivastava@upgrad.com");
            saveUser("Anand Kulkarni", "session.manager@university-ops.edu.in", "SESSION_MANAGER", "sandeep1.shrivastava@upgrad.com");
            saveUser("Prof. Meera Nair", "exam.manager@university-ops.edu.in", "EXAM_MANAGER", "sandeep1.shrivastava@upgrad.com");
            saveUser("Vikramjit Rao", "auditor@university-ops.edu.in", "AUDITOR", "");
        }
        if (uniRepo.count() == 0) {
            saveUni("D.Y. Patil Deemed to be University, Navi Mumbai", "DYPU", "BBA,BCA,MBA,MCA", "alliance.dypu@upgrad.com");
            saveUni("Sri Venkateswara University (CDOE), Tirupati", "SVU", "BA,B.Com,M.Com,MA Economics", "alliance.svu@upgrad.com");
            saveUni("Kurukshetra University (CDOE)", "KUK", "BA,B.Com,BBA,BCA,MBA,MCA", "alliance.kuk@upgrad.com");
            saveUni("Jain (Deemed-to-be University), Bengaluru", "JAIN", "BBA,B.Com,MBA,MCA", "alliance.jain@upgrad.com");
        }
    }

    private void saveUser(String name, String email, String role, String mgr) {
        UserAccount u = new UserAccount();
        u.name = name; u.email = email; u.role = role; u.reportingManagerEmail = mgr; u.active = true;
        userRepo.save(u);
    }

    private void saveUni(String name, String shortName, String progs, String alliance) {
        University u = new University();
        u.name = name; u.shortName = shortName; u.programsCsv = progs; u.alliancePartnerEmail = alliance;
        uniRepo.save(u);
    }

    private void logAudit(String actor, String action, String details) {
        AuditLog log = new AuditLog();
        log.timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"));
        log.actorEmail = actor;
        log.action = action;
        log.details = details;
        auditRepo.save(log);
    }

    @GetMapping(value = "/stream", produces = MediaType.TEXT_EVENT_STREAM_VALUE)
    public SseEmitter streamUpdates() {
        return liveService.subscribe();
    }

    @PostMapping("/auth/request-otp")
    public ResponseEntity<?> requestOtp(@RequestBody Map<String, String> body) {
        String email = body.getOrDefault("email", "").trim().toLowerCase();
        Optional<UserAccount> userOpt = userRepo.findByEmailIgnoreCase(email);
        if (userOpt.isEmpty() || !userOpt.get().active) {
            return ResponseEntity.status(403).body(Map.of("error", "Access Denied: Email not registered or inactive."));
        }
        String code = String.valueOf(100000 + new Random().nextInt(900000));
        otpCache.put(email, code);
        boolean emailed = liveService.sendEmail(email, null,
                "Academic Command Portal - 6-Digit Login OTP",
                "Your verification code is: " + code + "\nValid for 5 minutes.");
        return ResponseEntity.ok(Map.of("status", "sent", "emailed", emailed, "sandboxOtp", code, "user", userOpt.get()));
    }

    @PostMapping("/auth/verify-otp")
    public ResponseEntity<?> verifyOtp(@RequestBody Map<String, String> body) {
        String email = body.getOrDefault("email", "").trim().toLowerCase();
        String code = body.getOrDefault("code", "").trim();
        if (!code.equals(otpCache.get(email))) {
            return ResponseEntity.status(401).body(Map.of("error", "Invalid 6-digit OTP code."));
        }
        otpCache.remove(email);
        logAudit(email, "LOGIN", "Authenticated via 6-digit OTP");
        return ResponseEntity.ok(Map.of("user", userRepo.findByEmailIgnoreCase(email).orElseThrow()));
    }

    @GetMapping("/state")
    public Map<String, Object> getPortalState() {
        return Map.of(
                "universities", uniRepo.findAll(),
                "activities", activityRepo.findAllByOrderByIdDesc(),
                "depository", depRepo.findAll(),
                "users", userRepo.findAll(),
                "auditLogs", auditRepo.findTop50ByOrderByIdDesc()
        );
    }

    @PostMapping("/upload-calendar")
    @SuppressWarnings("unchecked")
    public Map<String, Object> uploadAndExtract(
            @RequestParam(value = "file", required = false) MultipartFile file,
            @RequestParam(value = "rawText", defaultValue = "") String rawText,
            @RequestParam(value = "university", defaultValue = "") String university,
            @RequestParam(value = "batch", defaultValue = "July 2026") String batch,
            @RequestParam(value = "semester", defaultValue = "Sem 1") String semester,
            @RequestParam(value = "actorEmail", defaultValue = "system") String actorEmail) throws Exception {

        String fileText = extractionService.extractTextFromFile(file);
        String combined = (fileText + "\n" + rawText).trim();
        List parsed = extractionService.parseMilestones(combined, university, batch, semester);

        List<AcademicActivity> saved = new ArrayList<>();
        for (Object obj : parsed) {
            Map<String, Object> m = (Map<String, Object>) obj;
            AcademicActivity act = new AcademicActivity();
            act.university = (String) m.get("university");
            act.admissionBatch = (String) m.get("admissionBatch");
            act.program = (String) m.get("program");
            act.semester = (String) m.get("semester");
            act.department = (String) m.get("department");
            act.category = (String) m.get("category");
            act.title = (String) m.get("title");
            act.displayDate = (String) m.get("displayDate");
            act.endDate = (String) m.getOrDefault("endDate", LocalDate.now().plusDays(4).toString());
            act.status = "Planned";
            act.lastUpdatedBy = actorEmail;
            saved.add(activityRepo.save(act));
        }

        if (!saved.isEmpty()) {
            String uName = saved.get(0).university;
            boolean exists = uniRepo.findAll().stream().anyMatch(u -> u.name != null && u.name.equalsIgnoreCase(uName));
            if (!exists && uName != null && !uName.isBlank()) {
                University nu = new University();
                nu.name = uName;
                uniRepo.save(nu);
            }
            DepositoryDocument doc = new DepositoryDocument();
            doc.university = saved.get(0).university;
            doc.admissionBatch = saved.get(0).admissionBatch;
            doc.fileName = (file != null && !file.isEmpty()) ? file.getOriginalFilename() : "Manual_Calendar_Import.txt";
            doc.extractedCount = saved.size();
            doc.uploadedAt = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd hh:mm a"));
            doc.status = "Verified & Archived";
            depRepo.save(doc);
            logAudit(actorEmail, "CALENDAR_SYNC", "Extracted " + saved.size() + " milestones for " + doc.university);
            liveService.broadcastRefresh("New calendar synced by " + actorEmail);
        }

        return Map.of("count", saved.size(), "activities", saved, "milestones", saved);
    }

    @PutMapping("/activities/{id}")
    public AcademicActivity updateActivity(@PathVariable Long id, @RequestBody Map<String, String> updates) {
        AcademicActivity act = activityRepo.findById(id).orElseThrow();
        String actor = updates.getOrDefault("actorEmail", "team-member");

        if (updates.containsKey("status")) act.status = updates.get("status");
        if (updates.containsKey("displayDate")) act.displayDate = updates.get("displayDate");
        if (updates.containsKey("endDate")) act.endDate = updates.get("endDate");
        if (updates.containsKey("notes")) act.notes = updates.get("notes");
        if (updates.containsKey("managerDeadline")) {
            act.managerDeadline = updates.get("managerDeadline");
            liveService.sendEmail(actor, "sandeep1.shrivastava@upgrad.com",
                    "SLA Commitment Recorded: " + act.title,
                    "University: " + act.university + "\nMilestone: " + act.title + "\nCommitted Deadline: " + act.managerDeadline);
        }
        if (updates.containsKey("hodActualDate")) {
            act.hodActualDate = updates.get("hodActualDate");
            Map<String, String> eval = slaService.evaluateSlaVariance(act.hodActualDate, act.endDate);
            act.slaTimeliness = updates.getOrDefault("slaTimeliness", eval.get("timeliness"));
            act.notes = eval.get("varianceLabel");
            act.status = "Delayed".equals(act.slaTimeliness) ? "Delayed" : "Closed / Verified";
        }
        act.lastUpdatedBy = actor;
        AcademicActivity updated = activityRepo.save(act);
        logAudit(actor, "UPDATE_MILESTONE", act.title + " -> Status: " + act.status);
        liveService.broadcastRefresh("Milestone updated by " + actor);
        return updated;
    }

    @PostMapping("/run-sla-sweep")
    public Map<String, Object> triggerSlaSweep(@RequestBody(required = false) Map<String, String> body) {
        int dispatched = slaService.runFiveWorkingDaySweep();
        String actor = (body != null) ? body.getOrDefault("actorEmail", "admin") : "admin";
        logAudit(actor, "MANUAL_SLA_SWEEP", "Triggered 5-working-day check (" + dispatched + " reminders sent)");
        return Map.of("dispatched", dispatched);
    }

    @PostMapping("/users")
    public UserAccount createUser(@RequestBody UserAccount newUser) {
        newUser.active = true;
        UserAccount saved = userRepo.save(newUser);
        logAudit("admin", "ADD_USER", "Provisioned " + saved.email + " (" + saved.role + ")");
        liveService.broadcastRefresh("New user provisioned");
        return saved;
    }
}