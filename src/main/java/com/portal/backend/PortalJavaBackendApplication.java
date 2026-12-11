package com.portal.backend;

import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.scheduling.annotation.EnableScheduling;

@SpringBootApplication
@EnableScheduling
public class PortalJavaBackendApplication {
    public static void main(String[] args) {
        SpringApplication.run(PortalJavaBackendApplication.class, args);
    }
}