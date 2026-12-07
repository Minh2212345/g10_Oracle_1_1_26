package com.example.datn.config;

import jakarta.persistence.AttributeConverter;
import jakarta.persistence.Converter;

/**
 * SQL Server stored flags as BIT. This Oracle schema stores them as NUMBER (0/1).
 */
@Converter(autoApply = true)
public class OracleBooleanConverter implements AttributeConverter<Boolean, Integer> {

    @Override
    public Integer convertToDatabaseColumn(Boolean attribute) {
        if (attribute == null) {
            return null;
        }
        return attribute ? 1 : 0;
    }

    @Override
    public Boolean convertToEntityAttribute(Integer dbData) {
        if (dbData == null) {
            return null;
        }
        return dbData != 0;
    }
}
