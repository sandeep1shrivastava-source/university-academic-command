package com.portal.backend;


import java.util.concurrent.CompletableFuture;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.mail.SimpleMailMessage;
import org.springframework.mail.javamail.JavaMailSender;
import org.springframework.stereotype.Service;
import org.springframework.web.servlet.mvc.method.annotation.SseEmitter;

import java.util.List;
import java.util.concurrent.CopyOnWriteArrayList;

@Service
public class EmailAndLiveService {

    private final JavaMailSender mailSender;
    private final List<SseEmitter> emitters = new CopyOnWriteArrayList<>();

    @Value("${spring.mail.username:}")
    private String mailFrom;

    public EmailAndLiveService(JavaMailSender mailSender) {
        this.mailSender = mailSender;
    }

    public SseEmitter subscribe() {
        SseEmitter emitter = new SseEmitter(0L);
        emitters.add(emitter);
        emitter.onCompletion(() -> emitters.remove(emitter));
        emitter.onTimeout(() -> emitters.remove(emitter));
        emitter.onError(e -> emitters.remove(emitter));
        return emitter;
    }

    public void broadcastRefresh(String eventMessage) {
        for (SseEmitter emitter : emitters) {
            try {
                emitter.send(SseEmitter.event().name("portal-update").data(eventMessage));
            } catch (Exception e) {
                emitters.remove(emitter);
            }
        }
    }

    public boolean sendEmail(String to, String cc, String subject, String body) {
        if (mailFrom == null || mailFrom.isBlank() || mailFrom.contains("your-sender-email")) {
            return false; // Sandbox mode until real SMTP credentials are set in application.properties
        }
        try {
            SimpleMailMessage msg = new SimpleMailMessage();
            msg.setFrom(mailFrom);
            msg.setTo(to);
            if (cc != null && !cc.isBlank()) {
                msg.setCc(cc);
            }
            msg.setSubject(subject);
            msg.setText(body);
            CompletableFuture.runAsync(() -> { try { mailSender.send(msg); } catch (Exception ex) { System.err.println("[OTP-Mail] Async dispatch skipped/failed: " + ex.getMessage()); } });
            return true;
        } catch (Exception e) {
            System.err.println("SMTP Dispatch Warning: " + e.getMessage());
            return false;
        }
    }
}