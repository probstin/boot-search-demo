package com.example.demo.api;

import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.servlet.mvc.method.annotation.StreamingResponseBody;

import com.example.demo.service.ElasticsearchExcelExportService;

import lombok.RequiredArgsConstructor;

@RequiredArgsConstructor
@CrossOrigin("*")
@RestController
@RequestMapping("/api/exports")
public class ExcelExportController {

    private final ElasticsearchExcelExportService exportService;

    @PostMapping("/search-results")
    public ResponseEntity<StreamingResponseBody> exportSearchResults(
            @RequestBody ExcelExportRequest request) {
        String resolvedFileName = resolveFileName(request.fileName());

        StreamingResponseBody body = outputStream -> exportService.exportToExcel(request, outputStream);

        return ResponseEntity.ok()
                .header(
                        HttpHeaders.CONTENT_DISPOSITION,
                        ContentDisposition.attachment()
                                .filename(resolvedFileName)
                                .build()
                                .toString())
                .contentType(MediaType.parseMediaType(
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                .body(body);
    }

    private String resolveFileName(String fileName) {
        if (fileName == null || fileName.isBlank()) {
            return "search-results.xlsx";
        }
        return fileName.endsWith(".xlsx") ? fileName : fileName + ".xlsx";
    }
}