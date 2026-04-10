package com.example.demo.service;

import java.io.IOException;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Collection;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.opensearch.client.Request;
import org.opensearch.client.Response;
import org.opensearch.client.RestClient;
import org.springframework.stereotype.Service;

import com.example.demo.api.ExcelExportRequest;
import com.example.demo.api.ExportColumn;

import tools.jackson.core.type.TypeReference;
import tools.jackson.databind.ObjectMapper;

@Service
public class ElasticsearchExcelExportService {

    private static final int PAGE_SIZE = 500;
    private static final int ROW_WINDOW_SIZE = 100;
    private static final String PIT_KEEP_ALIVE = "2m";

    private final RestClient restClient;
    private final ObjectMapper objectMapper;

    public ElasticsearchExcelExportService(RestClient restClient, ObjectMapper objectMapper) {
        this.restClient = restClient;
        this.objectMapper = objectMapper;
    }

    public void exportToExcel(ExcelExportRequest request, OutputStream outputStream) throws IOException {
        validateRequest(request);

        String pitId = null;
        SXSSFWorkbook workbook = new SXSSFWorkbook(ROW_WINDOW_SIZE);
        workbook.setCompressTempFiles(true);

        try {
            Sheet sheet = workbook.createSheet("Results");
            CellStyle headerStyle = createHeaderStyle(workbook);

            writeHeader(sheet, request.columns(), headerStyle);

            pitId = createPit(request.searchRequest().indexName());

            List<Object> searchAfter = null;
            int rowNum = 1;

            while (true) {
                Map<String, Object> searchBody = buildSearchBody(request, pitId, searchAfter);
                SearchPage page = executeSearch(searchBody);

                if (page.updatedPitId() != null && !page.updatedPitId().isBlank()) {
                    pitId = page.updatedPitId();
                }

                if (page.hits().isEmpty()) {
                    break;
                }

                for (Map<String, Object> hit : page.hits()) {
                    @SuppressWarnings("unchecked")
                    Map<String, Object> source = (Map<String, Object>) hit.get("_source");

                    Row row = sheet.createRow(rowNum++);
                    writeDataRow(row, source, request.columns());
                }

                if (rowNum % 1000 == 0 && sheet instanceof SXSSFSheet sxssfSheet) {
                    sxssfSheet.flushRows(200);
                }

                searchAfter = page.lastSortValues();
                if (searchAfter == null || searchAfter.isEmpty()) {
                    break;
                }
            }

            workbook.write(outputStream);
            outputStream.flush();
        } finally {
            try {
                if (pitId != null && !pitId.isBlank()) {
                    deletePit(pitId);
                }
            } catch (Exception ignored) {
                // intentionally swallow PIT cleanup failures
            }

            workbook.dispose();
            workbook.close();
        }
    }

    private void validateRequest(ExcelExportRequest request) {
        if (request == null || request.searchRequest() == null) {
            throw new IllegalArgumentException("searchRequest is required");
        }

        if (request.searchRequest().indexName() == null || request.searchRequest().indexName().isBlank()) {
            throw new IllegalArgumentException("indexName is required");
        }

        if (request.searchRequest().body() == null || request.searchRequest().body().isEmpty()) {
            throw new IllegalArgumentException("searchRequest.body is required");
        }

        if (request.columns() == null || request.columns().isEmpty()) {
            throw new IllegalArgumentException("At least one export column is required");
        }

        // Add allow-list validation here if desired:
        // - allowed index aliases
        // - allowed column fields
        // - allowed sort fields
    }

    /**
     * Elasticsearch 8.x:
     * POST /{index}/_pit?keep_alive=2m
     */
    private String createPit(String indexName) throws IOException {
        Request request = new Request(
                "POST",
                "/" + indexName + "/_pit?keep_alive=" + PIT_KEEP_ALIVE);

        Response response = restClient.performRequest(request);
        Map<String, Object> json = readJson(response);

        Object pitId = json.get("id");
        if (pitId == null || pitId.toString().isBlank()) {
            throw new IllegalStateException("Elasticsearch did not return PIT id");
        }

        return pitId.toString();
    }

    /**
     * Elasticsearch 8.x:
     * DELETE /_pit
     * { "id": "..." }
     */
    private void deletePit(String pitId) throws IOException {
        Request request = new Request("DELETE", "/_pit");
        request.setJsonEntity(objectMapper.writeValueAsString(Map.of("id", pitId)));
        restClient.performRequest(request);
    }

    private Map<String, Object> buildSearchBody(
            ExcelExportRequest request,
            String pitId,
            List<Object> searchAfter) {
        Map<String, Object> body = deepCopy(request.searchRequest().body());

        // Remove UI/search-session-only fields that should not drive full export
        // retrieval.
        body.remove("from");
        body.remove("size");
        body.remove("pit");
        body.remove("search_after");
        body.remove("aggs");
        body.remove("highlight");

        body.put("track_total_hits", true);
        body.put("size", PAGE_SIZE);
        body.put("pit", Map.of(
                "id", pitId,
                "keep_alive", PIT_KEEP_ALIVE));

        ensureStableSort(body);

        if (searchAfter != null && !searchAfter.isEmpty()) {
            body.put("search_after", searchAfter);
        }

        return body;
    }

    /**
     * search_after requires deterministic sort values.
     * Add a tiebreaker if the request does not already have one.
     */
    @SuppressWarnings("unchecked")
    private void ensureStableSort(Map<String, Object> body) {
        Object sortObj = body.get("sort");

        if (sortObj instanceof List<?> existingSort && !existingSort.isEmpty()) {
            body.put("sort", new ArrayList<>((List<Object>) existingSort));
            return;
        }

        // Fallback only if the request provides no sort at all.
        // With PIT, Elasticsearch adds an implicit _shard_doc tiebreaker.
        body.put("sort", List.of(
                Map.of("_shard_doc", Map.of("order", "asc"))));
    }

    /**
     * Elasticsearch 8.x:
     * POST /_search with PIT in body, not index in URL.
     * Search responses can return a refreshed pit_id; always use the latest one.
     */
    private SearchPage executeSearch(Map<String, Object> searchBody) throws IOException {
        Request request = new Request("POST", "/_search");
        request.setJsonEntity(objectMapper.writeValueAsString(searchBody));

        Response response = restClient.performRequest(request);
        Map<String, Object> json = readJson(response);

        @SuppressWarnings("unchecked")
        Map<String, Object> hitsWrapper = (Map<String, Object>) json.getOrDefault("hits", Map.of());

        @SuppressWarnings("unchecked")
        List<Map<String, Object>> hits = (List<Map<String, Object>>) hitsWrapper.getOrDefault("hits", List.of());

        String updatedPitId = null;
        Object pitObj = json.get("pit_id");
        if (pitObj != null && !pitObj.toString().isBlank()) {
            updatedPitId = pitObj.toString();
        }

        List<Object> lastSort = null;
        if (!hits.isEmpty()) {
            Map<String, Object> lastHit = hits.get(hits.size() - 1);

            @SuppressWarnings("unchecked")
            List<Object> sortValues = (List<Object>) lastHit.get("sort");

            lastSort = sortValues;
        }

        return new SearchPage(hits, lastSort, updatedPitId);
    }

    private void writeHeader(Sheet sheet, List<ExportColumn> columns, CellStyle headerStyle) {
        Row headerRow = sheet.createRow(0);

        for (int i = 0; i < columns.size(); i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(columns.get(i).header());
            cell.setCellStyle(headerStyle);
        }
    }

    private void writeDataRow(Row row, Map<String, Object> source, List<ExportColumn> columns) {
        for (int i = 0; i < columns.size(); i++) {
            ExportColumn column = columns.get(i);
            Object value = resolveFieldValue(source, column.field());

            Cell cell = row.createCell(i);
            setCellValue(cell, value);
        }
    }

    @SuppressWarnings("unchecked")
    private Object resolveFieldValue(Map<String, Object> source, String fieldPath) {
        String[] parts = fieldPath.split("\\.");
        Object current = source;

        for (String part : parts) {
            if (!(current instanceof Map<?, ?> map)) {
                return null;
            }
            current = ((Map<String, Object>) map).get(part);
            if (current == null) {
                return null;
            }
        }

        if (current instanceof Collection<?> collection) {
            return collection.stream()
                    .map(String::valueOf)
                    .collect(Collectors.joining(", "));
        }

        return current;
    }

    private void setCellValue(Cell cell, Object value) {
        if (value == null) {
            cell.setBlank();
            return;
        }

        if (value instanceof Number number) {
            cell.setCellValue(number.doubleValue());
            return;
        }

        if (value instanceof Boolean bool) {
            cell.setCellValue(bool);
            return;
        }

        cell.setCellValue(String.valueOf(value));
    }

    private CellStyle createHeaderStyle(Workbook workbook) {
        Font font = workbook.createFont();
        font.setBold(true);

        CellStyle style = workbook.createCellStyle();
        style.setFont(font);
        return style;
    }

    private Map<String, Object> readJson(Response response) throws IOException {
        return objectMapper.readValue(
                response.getEntity().getContent(),
                new TypeReference<Map<String, Object>>() {
                });
    }

    private Map<String, Object> deepCopy(Map<String, Object> source) {
        return objectMapper.convertValue(
                source,
                new TypeReference<Map<String, Object>>() {
                });
    }

    private record SearchPage(
            List<Map<String, Object>> hits,
            List<Object> lastSortValues,
            String updatedPitId) {
    }
}