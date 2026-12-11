package com.portal.backend;

import org.springframework.scheduling.annotation.Scheduled;
import org.springframework.stereotype.Service;

import java.time.DayOfWeek;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.time.temporal.ChronoUnit;
import java.util.List;
import java.util.Map;
import java.util.Optional;

@Service
public class SlaAndReminderService {

    private final ActivityRepo activityRepo;
    private final UniversityRepo uniRepo;
    private final AuditRepo auditRepo;
    private final EmailAndLiveService liveService;

    public SlaAndReminderService(ActivityRepo activityRepo, UniversityRepo uniRepo,
                                 AuditRepo auditRepo, EmailAndLiveService liveService) {
        this.activityRepo = activityRepo;
        this.uniRepo = uniRepo;
        this.auditRepo = auditRepo;
        this.liveService = liveService;
    }

    // Runs Mon-Fri at 09:00 AM IST automatically
    @Scheduled(cron = "0 0 9 * * MON-FRI")
    public int runFiveWorkingDaySweep() {
        LocalDate today = LocalDate.now();
        List<AcademicActivity> activities = activityRepo.findAll();
        int sentCount = 0;

        for (AcademicActivity act : activities) {
            if (act.allianceReminderSent || "Completed".equals(act.status) || "Closed / Verified".equals(act.status)) {
                continue;
            }
            if (act.endDate == null || act.endDate.isBlank()) {
                continue;
            }
            try {
                LocalDate targetDate = LocalDate.parse(act.endDate.substring(0, 10));
                long workingDays = countWorkingDaysBetween(today, targetDate);

                if (workingDays >= 0 && workingDays <= 5) {
                    Optional<University> uniOpt = uniRepo.findByNameIgnoreCase(act.university);
                    String partnerEmail = uniOpt.map(u -> u.alliancePartnerEmail).orElse("alliance.ops@upgrad.com");

                    liveService.sendEmail(
                            partnerEmail,
                            "sandeep1.shrivastava@upgrad.com",
                            "5-Working-Day SLA Reminder: " + act.title + " (" + act.university + ")",
                            "Dear Alliance Partner,\n\nThis is an automated 5-working-day advance reminder for:\n" +
                            "University: " + act.university + "\n" +
                            "Batch / Program: " + act.admissionBatch + " / " + act.program + "\n" +
                            "Milestone: " + act.title + "\n" +
                            "Scheduled Window: " + act.displayDate + " (Target Date: " + act.endDate + ")\n\n" +
                            "Please confirm readiness with the respective department.\n\nRegards,\nAcademic Command Center"
                    );

                    act.allianceReminderSent = true;
                    activityRepo.save(act);

                    AuditLog log = new AuditLog();
                    log.timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"));
                    log.actorEmail = "SYSTEM_SCHEDULER";
                    log.action = "5_DAY_SLA_REMINDER";
                    log.details = "Dispatched reminder to " + partnerEmail + " for: " + act.title;
                    auditRepo.save(log);
                    sentCount++;
                }
            } catch (Exception ignored) {
            }
        }

        if (sentCount > 0) {
            liveService.broadcastRefresh("Dispatched " + sentCount + " Alliance Partner 5-day SLA reminders");
        }
        return sentCount;
    }

    public long countWorkingDaysBetween(LocalDate start, LocalDate end) {
        if (end.isBefore(start)) return -1;
        long days = 0;
        LocalDate cursor = start;
        while (cursor.isBefore(end)) {
            cursor = cursor.plusDays(1);
            DayOfWeek dow = cursor.getDayOfWeek();
            if (dow != DayOfWeek.SATURDAY && dow != DayOfWeek.SUNDAY) {
                days++;
            }
        }
        return days;
    }

    public Map<String, String> evaluateSlaVariance(String actualDateIso, String plannedEndDateIso) {
        try {
            LocalDate actual = LocalDate.parse(actualDateIso.substring(0, 10));
            LocalDate planned = (plannedEndDateIso != null && plannedEndDateIso.length() >= 10)
                    ? LocalDate.parse(plannedEndDateIso.substring(0, 10))
                    : actual;
            long diff = ChronoUnit.DAYS.between(planned, actual);
            if (diff < 0) {
                return Map.of("timeliness", "In Advance", "varianceLabel", Math.abs(diff) + " day(s) early");
            } else if (diff == 0) {
                return Map.of("timeliness", "On Time", "varianceLabel", "Exact target date");
            } else {
                return Map.of("timeliness", "Delayed", "varianceLabel", diff + " day(s) overdue");
            }
        } catch (Exception e) {
            return Map.of("timeliness", "On Time", "varianceLabel", "Verified");
        }
    }
}