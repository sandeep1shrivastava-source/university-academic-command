package com.portal.backend.repository;

import com.portal.backend.model.NotificationRule;
import org.springframework.data.jpa.repository.JpaRepository;

public interface NotificationRuleRepository extends JpaRepository<NotificationRule, String> {
}