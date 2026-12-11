package com.portal.backend.controller;

import com.portal.backend.model.*;
import com.portal.backend.repository.*;
import com.portal.backend.service.UniversalIngestionService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.mail.javamail.JavaMailSender;
import org.springframework.mail.javamail.MimeMessageHelper;
import jakarta.mail.internet.MimeMessage;
import org.springframework.web.bind.annotation.*;

import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.concurrent.CompletableFuture;

@RestController
@RequestMapping("/api/parity")
@CrossOrigin(origins = "*")
public class GovernanceParityController {

    @Autowired private AlliancePartnerTrackerRepository allianceRepo;
    @Autowired private NotificationRuleRepository notifRepo;
    @Autowired private EmailDispatchLogRepository logRepo;
    @Autowired private UniversalIngestionService ingestionService;
    @Autowired(required = false) private JavaMailSender mailSender;

    @GetMapping("/alliance-trackers")
    public List<AlliancePartnerTracker> getAllAllianceTrackers() {
        return allianceRepo.findAll();
    }

    @PostMapping("/alliance-reminder")
    public Map<String, Object> triggerAllianceReminder(@RequestBody Map<String, String> payload) {
        String uni = payload.getOrDefault("university", "");
        String batch = payload.getOrDefault("intakeBatch", "July 2026");
        String emails = payload.getOrDefault("allianceEmails", "");
        String adminName = payload.getOrDefault("adminName", "Dr. Sandeep Shrivastava (Associate Director)");
        String reason = payload.getOrDefault("reason", "Automated 5-Working-Day Follow-Up Reminder");

        LocalDate today = LocalDate.now();
        LocalDate nextRem = ingestionService.addWorkingDays(today, 5);

        AlliancePartnerTracker tracker = allianceRepo.findByUniversityAndIntakeBatch(uni, batch)
                .orElseGet(AlliancePartnerTracker::new);
        tracker.setUniversity(uni);
        tracker.setIntakeBatch(batch);
        if (!emails.isBlank()) tracker.setAllianceEmails(emails);
        tracker.setLastSentDate(today.toString());
        tracker.setNextReminderDate(nextRem.toString());
        tracker.setReminderCount((tracker.getReminderCount() == null ? 0 : tracker.getReminderCount()) + 1);
        tracker.setStatus("Awaiting Official Calendar Update");
        allianceRepo.save(tracker);

        String subject = "[Action Required | Follow-Up #" + tracker.getReminderCount() + "] Official Academic Calendar Update – " + uni + " (" + batch + ")";
        String ccList = notifRepo.findById("ALLIANCE_PARTNER").map(NotificationRule::getCcEmails).orElse("");
        dispatchLoggedEmail(tracker.getAllianceEmails(), ccList, subject, "Alliance Schedule Coordination (" + uni + ")", 1,
                "Dear Alliance Partner,<br/><br/>Trigger: <b>" + reason + "</b> by <b>" + adminName + "</b>.<br/>Please upload the official calendar for <b>" + uni + " (" + batch + ")</b>. Next reminder scheduled in 5 working days (<b>" + nextRem + "</b>).");

        return Map.of("tracker", tracker, "provisionalRows", ingestionService.buildProvisionalYtbpRows(uni, batch, payload.getOrDefault("program", "MBA")));
    }

    @PostMapping("/alliance-stop")
    public void stopAllianceReminders(@RequestBody Map<String, String> payload) {
        String uni = payload.getOrDefault("university", "");
        String batch = payload.getOrDefault("intakeBatch", "July 2026");
        allianceRepo.findByUniversityAndIntakeBatch(uni, batch).ifPresent(t -> {
            t.setStatus("✅ Calendar Uploaded (Reminders Stopped)");
            allianceRepo.save(t);
        });
    }

    @GetMapping("/notification-rules")
    public List<NotificationRule> getNotificationRules() {
        return notifRepo.findAll();
    }

    @PostMapping("/notification-rules")
    public List<NotificationRule> saveNotificationRules(@RequestBody List<NotificationRule> rules) {
        return notifRepo.saveAll(rules);
    }

    @GetMapping("/email-logs")
    public List<EmailDispatchLog> getEmailLogs() {
        return logRepo.findAllByOrderByIdDesc();
    }

    @PostMapping("/fetch-drive")
    public Map<String, Object> fetchDriveContent(@RequestBody Map<String, String> payload) {
        String url = payload.getOrDefault("url", "");
        String text = ingestionService.fetchGoogleDriveOrSheetText(url);
        return Map.of("success", !text.isBlank(), "text", text, "detectedPrograms", ingestionService.detectPrograms(text));
    }

    public void dispatchLoggedEmail(String toCsv, String ccCsv, String subject, String headline, int taskCount, String htmlBody) {
        EmailDispatchLog log = new EmailDispatchLog();
        log.setTimestamp(LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd hh:mm a")));
        log.setRecipients(toCsv == null || toCsv.isBlank() ? "Not Configured" : toCsv);
        log.setCc(ccCsv == null || ccCsv.isBlank() ? "—" : ccCsv);
        log.setSubject(subject);
        log.setHeadline(headline);
        log.setTaskCount(taskCount);

        if (mailSender == null || toCsv == null || !toCsv.contains("@")) {
            log.setDeliveryStatus("Logged in Portal (SMTP Skipped)");
            logRepo.save(log);
            return;
        }
        log.setDeliveryStatus("Dispatched Async via SMTP");
        EmailDispatchLog saved = logRepo.save(log);

        CompletableFuture.runAsync(() -> {
            try {
                MimeMessage msg = mailSender.createMimeMessage();
                MimeMessageHelper helper = new MimeMessageHelper(msg, true, "UTF-8");
                helper.setTo(Arrays.stream(toCsv.split(",")).map(String::trim).filter(s -> s.contains("@")).toArray(String[]::new));
                if (ccCsv != null && ccCsv.contains("@")) {
                    helper.setCc(Arrays.stream(ccCsv.split(",")).map(String::trim).filter(s -> s.contains("@")).toArray(String[]::new));
                }
                helper.setSubject(subject);
                helper.setText(htmlBody, true);
                mailSender.send(msg);
                saved.setDeliveryStatus("✅ Sent Live via SMTP");
                logRepo.save(saved);
            } catch (Exception ex) {
                saved.setDeliveryStatus("⚠️ SMTP Timeout/Blocked: " + ex.getMessage());
                logRepo.save(saved);
            }
        });
    }
}