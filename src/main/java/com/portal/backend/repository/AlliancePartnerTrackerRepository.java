package com.portal.backend.repository;

import com.portal.backend.model.AlliancePartnerTracker;
import org.springframework.data.jpa.repository.JpaRepository;
import java.util.Optional;

public interface AlliancePartnerTrackerRepository extends JpaRepository<AlliancePartnerTracker, Long> {
    Optional<AlliancePartnerTracker> findByUniversityAndIntakeBatch(String university, String intakeBatch);
}