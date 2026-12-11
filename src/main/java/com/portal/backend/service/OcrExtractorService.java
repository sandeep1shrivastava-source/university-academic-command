package com.portal.backend.service;

import net.sourceforge.tess4j.Tesseract;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.File;
import java.nio.file.Files;

@Service
public class OcrExtractorService {

    public String extractTextFromImageOrPdf(MultipartFile file) {
        try {
            Tesseract tesseract = new Tesseract();
            tesseract.setDatapath("/usr/share/tesseract-ocr/5/tessdata");
            tesseract.setLanguage("eng");

            String filename = file.getOriginalFilename() != null ? file.getOriginalFilename().toLowerCase() : "";
            if (filename.endsWith(".pdf")) {
                File tempPdf = Files.createTempFile("upload_", ".pdf").toFile();
                file.transferTo(tempPdf);
                String text = tesseract.doOCR(tempPdf);
                tempPdf.delete();
                return text;
            } else {
                BufferedImage img = ImageIO.read(file.getInputStream());
                return img != null ? tesseract.doOCR(img) : "";
            }
        } catch (Exception e) {
            System.err.println("[OCR] Extraction fallback failed: " + e.getMessage());
            return "";
        }
    }
}