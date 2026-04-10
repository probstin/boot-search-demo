package com.example.demo.service;

import java.io.IOException;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Collection;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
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
public class OpenSearchExcelExportService {

    private static final int PAGE_SIZE = 500;
    private static final int ROW_WINDOW_SIZE = 100;
    private static final String PIT_KEEP_ALIVE = "2m";

    private final RestClient restClient;
    private final ObjectMapper objectMapper;

    public OpenSearchExcelExportService(RestClient restClient, ObjectMapper objectMapper) {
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

                if (page.hits().isEmpty()) {
                    break;
                }

                for (Map<String, Object> hit : page.hits()) {
                    @SuppressWarnings("unchecked")
                    Map<String, Object> source = (Map<String, Object>) hit.get("_source");
                    Row row = sheet.createRow(rowNum++);
                    writeDataRow(row, source, request.columns());
                }

                if (rowNum % 1000 == 0 && sheet instanceof org.apache.poi.xssf.streaming.SXSSFSheet sxssfSheet) {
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
                if (pitId != null) {
                    deletePit(pitId);
                }
            } catch (Exception ignored) {
            }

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
        if (request.columns() == null || request.columns().isEmpty()) {
            throw new IllegalArgumentException("At least one export column is required");
        }

        // Add allow-list validation here:
        // - allowed index aliases
        // - allowed column fields
        // - allowed sort fields
    }

    private String createPit(String indexName) throws IOException {
        Request request = new Request("POST", "/" + indexName + "/_search/point_in_time");
        Map<String, Object> body = Map.of("keep_alive", PIT_KEEP_ALIVE);
        request.setJsonEntity(objectMapper.writeValueAsString(body));

        Response response = restClient.performRequest(request);
        Map<String, Object> json = readJson(response);

        Object pitId = json.get("pit_id");
        if (pitId == null) {
            throw new IllegalStateException("OpenSearch did not return pit_id");
        }

        return pitId.toString();
    }

    private void deletePit(String pitId) throws IOException {
        Request request = new Request("DELETE", "/_search/point_in_time");
        request.setJsonEntity(objectMapper.writeValueAsString(Map.of("pit_id", pitId)));
        restClient.performRequest(request);
    }

    private Map<String, Object> buildSearchBody(
            ExcelExportRequest request,
            String pitId,
            List<Object> searchAfter) {
        Map<String, Object> originalBody = request.searchRequest().body();
        Map<String, Object> body = deepCopy(originalBody);

        body.remove("from");
        body.remove("size");
        body.remove("pit");
        body.remove("search_after");
        body.remove("aggs");
        body.remove("highlight");

        body.put("track_total_hits", true);
        body.put("size", PAGE_SIZE);
        body.put("pit", Map.of("id", pitId, "keep_alive", PIT_KEEP_ALIVE));

        ensureStableSort(body);

        if (searchAfter != null && !searchAfter.isEmpty()) {
            body.put("search_after", searchAfter);
        }

        return body;
    }

    @SuppressWarnings("unchecked")
    private void ensureStableSort(Map<String, Object> body) {
        Object sortObj = body.get("sort");
        List<Object> sortList;

        if (sortObj instanceof List<?> existingSort) {
            sortList = new ArrayList<>(existingSort);
        } else {
            sortList = new ArrayList<>();
        }

        boolean hasIdTiebreaker = sortList.stream()
                .anyMatch(item -> item instanceof Map<?, ?> map && map.containsKey("_id"));

        if (!hasIdTiebreaker) {
            sortList.add(Map.of("_id", Map.of("order", "asc")));
        }

        body.put("sort", sortList);
    }

    private SearchPage executeSearch(Map<String, Object> searchBody) throws IOException {
        Request request = new Request("POST", "/_search");
        request.setJsonEntity(objectMapper.writeValueAsString(searchBody));

        Response response = restClient.performRequest(request);
        Map<String, Object> json = readJson(response);

        @SuppressWarnings("unchecked")
        Map<String, Object> hitsWrapper = (Map<String, Object>) json.get("hits");

        @SuppressWarnings("unchecked")
        List<Map<String, Object>> hits = (List<Map<String, Object>>) hitsWrapper.getOrDefault("hits", List.of());

        List<Object> lastSort = null;
        if (!hits.isEmpty()) {
            Map<String, Object> lastHit = hits.get(hits.size() - 1);
            @SuppressWarnings("unchecked")
            List<Object> sortValues = (List<Object>) lastHit.get("sort");
            lastSort = sortValues;
        }

        return new SearchPage(hits, lastSort);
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
            return String.join(", ", collection.stream().map(String::valueOf).toList());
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
                new TypeReference<>() {
                });
    }

    private Map<String, Object> deepCopy(Map<String, Object> source) {
        return objectMapper.convertValue(source, new TypeReference<>() {
        });
    }

    private record SearchPage(List<Map<String, Object>> hits, List<Object> lastSortValues) {
    }
}
