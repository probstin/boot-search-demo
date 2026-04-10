package com.example.demo.api;

import java.util.Map;

public record SearchRequestPayload(
        String indexName,
        Map<String, Object> body) {
}