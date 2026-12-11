package com.portal.backend.repository;

import com.portal.backend.model.EmailDispatchLog;
import org.springframework.data.jpa.repository.JpaRepository;
import java.util.List;

public interface EmailDispatchLogRepository extends JpaRepository<EmailDispatchLog, Long> {
    List<EmailDispatchLog> findAllByOrderByIdDesc();
}