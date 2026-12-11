package com.portal.backend;

import jakarta.persistence.*;
import org.springframework.data.jpa.repository.JpaRepository;
import java.util.List;
import java.util.Optional;

@Entity
class UserAccount {
    @Id @GeneratedValue(strategy = GenerationType.IDENTITY)
    public Long id;
    public String name;
    @Column(unique = true)
    public String email;
    public String role;
    public String reportingManagerEmail;
    public boolean active = true;
}

@Entity
class University {
    @Id @GeneratedValue(strategy = GenerationType.IDENTITY)
    public Long id;
    public String name;
    public String shortName;
    public String programsCsv;
    public String alliancePartnerEmail;
}

@Entity
class AcademicActivity {
    @Id @GeneratedValue(strategy = GenerationType.IDENTITY)
    public Long id;
    public String university;
    public String admissionBatch;
    public String program;
    public String semester;
    public String department;
    public String category;
    @Column(length = 500)
    public String title;
    public String displayDate;
    public String endDate;
    public String status;
    public String managerDeadline;
    @Column(length = 1000)
    public String notes;
    public String hodActualDate;
    public String slaTimeliness;
    public String lastUpdatedBy;
    public boolean allianceReminderSent = false;
}

@Entity
class DepositoryDocument {
    @Id @GeneratedValue(strategy = GenerationType.IDENTITY)
    public Long id;
    public String university;
    public String admissionBatch;
    public String fileName;
    public int extractedCount;
    public String uploadedAt;
    public String status;
}

@Entity
class AuditLog {
    @Id @GeneratedValue(strategy = GenerationType.IDENTITY)
    public Long id;
    public String timestamp;
    public String actorEmail;
    public String action;
    @Column(length = 1000)
    public String details;
}

interface UserRepo extends JpaRepository<UserAccount, Long> {
    Optional<UserAccount> findByEmailIgnoreCase(String email);
}
interface UniversityRepo extends JpaRepository<University, Long> {
    Optional<University> findByNameIgnoreCase(String name);
}
interface ActivityRepo extends JpaRepository<AcademicActivity, Long> {
    List<AcademicActivity> findAllByOrderByIdDesc();
}
interface DepositoryRepo extends JpaRepository<DepositoryDocument, Long> {}
interface AuditRepo extends JpaRepository<AuditLog, Long> {
    List<AuditLog> findTop50ByOrderByIdDesc();
}