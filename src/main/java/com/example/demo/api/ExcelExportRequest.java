package com.example.demo.api;

import java.util.List;

public record ExcelExportRequest(
        SearchRequestPayload searchRequest,
        String fileName,
        List<ExportColumn> columns) {
}

