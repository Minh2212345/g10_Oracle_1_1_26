package com.example.datn.config;

import jakarta.persistence.AttributeConverter;
import jakarta.persistence.Converter;

import java.time.LocalDate;

/**
 * Oracle columns NGAY_BAT_DAU, NGAY_KET_THUC and NHAN_VIEN.NGAY_SINH are VARCHAR2
 * storing ISO dates (yyyy-MM-dd), not DATE.
 */
@Converter
public class IsoLocalDateStringConverter implements AttributeConverter<LocalDate, String> {

    @Override
    public String convertToDatabaseColumn(LocalDate attribute) {
        return attribute == null ? null : attribute.toString();
    }

    @Override
    public LocalDate convertToEntityAttribute(String dbData) {
        if (dbData == null || dbData.isBlank()) {
            return null;
        }
        return LocalDate.parse(dbData.substring(0, 10));
    }
}
