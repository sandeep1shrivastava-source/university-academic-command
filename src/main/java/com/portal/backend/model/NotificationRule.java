package com.portal.backend.model;

import jakarta.persistence.*;

@Entity
@Table(name = "notification_rules")
public class NotificationRule {
    @Id
    private String departmentKey;

    @Column(length = 2000)
    private String primaryEmails;

    @Column(length = 2000)
    private String ccEmails;

    public String getDepartmentKey() { return departmentKey; }
    public void setDepartmentKey(String departmentKey) { this.departmentKey = departmentKey; }
    public String getPrimaryEmails() { return primaryEmails; }
    public void setPrimaryEmails(String primaryEmails) { this.primaryEmails = primaryEmails; }
    public String getCcEmails() { return ccEmails; }
    public void setCcEmails(String ccEmails) { this.ccEmails = ccEmails; }
}