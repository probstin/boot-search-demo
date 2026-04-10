package com.example.demo.config;

import org.apache.hc.core5.http.HttpHost;
import org.opensearch.client.RestClient;
import org.springframework.context.annotation.Bean;
import org.springframework.context.annotation.Configuration;

@Configuration
public class OpenSearchConfig {
    @Bean
    public RestClient restClient() {
        return RestClient.builder(
                new HttpHost("http", "localhost", 9200)
        ).build();
    }
}
