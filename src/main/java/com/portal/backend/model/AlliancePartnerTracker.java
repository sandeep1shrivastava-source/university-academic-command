package com.portal.backend.model;

import jakarta.persistence.*;

@Entity
@Table(name = "alliance_partner_tracker")
public class AlliancePartnerTracker {
    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private Long id;

    @Column(nullable = false)
    private String university;

    @Column(nullable = false)
    private String intakeBatch;

    @Column(length = 1000)
    private String allianceEmails;

    private String lastSentDate;
    private String nextReminderDate;
    private Integer reminderCount = 0;
    private String status;

    public Long getId() { return id; }
    public void setId(Long id) { this.id = id; }
    public String getUniversity() { return university; }
    public void setUniversity(String university) { this.university = university; }
    public String getIntakeBatch() { return intakeBatch; }
    public void setIntakeBatch(String intakeBatch) { this.intakeBatch = intakeBatch; }
    public String getAllianceEmails() { return allianceEmails; }
    public void setAllianceEmails(String allianceEmails) { this.allianceEmails = allianceEmails; }
    public String getLastSentDate() { return lastSentDate; }
    public void setLastSentDate(String lastSentDate) { this.lastSentDate = lastSentDate; }
    public String getNextReminderDate() { return nextReminderDate; }
    public void setNextReminderDate(String nextReminderDate) { this.nextReminderDate = nextReminderDate; }
    public Integer getReminderCount() { return reminderCount; }
    public void setReminderCount(Integer reminderCount) { this.reminderCount = reminderCount; }
    public String getStatus() { return status; }
    public void setStatus(String status) { this.status = status; }
}