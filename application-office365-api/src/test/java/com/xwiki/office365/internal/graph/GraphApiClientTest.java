/*
 * See the NOTICE file distributed with this work for additional
 * information regarding copyright ownership.
 *
 * This is free software; you can redistribute it and/or modify it
 * under the terms of the GNU Lesser General Public License as
 * published by the Free Software Foundation; either version 2.1 of
 * the License, or (at your option) any later version.
 *
 * This software is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the GNU
 * Lesser General Public License for more details.
 *
 * You should have received a copy of the GNU Lesser General Public
 * License along with this software; if not, write to the Free
 * Software Foundation, Inc., 51 Franklin St, Fifth Floor, Boston, MA
 * 02110-1301 USA, or see the FSF site: http://www.fsf.org.
 */
package com.xwiki.office365.internal.graph;

import java.io.IOException;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.concurrent.CompletableFuture;
import java.util.stream.Collectors;

import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.extension.RegisterExtension;
import org.mockito.ArgumentCaptor;
import org.xwiki.component.util.ReflectionUtils;
import org.xwiki.test.LogLevel;
import org.xwiki.test.junit5.LogCaptureExtension;
import org.xwiki.test.junit5.mockito.ComponentTest;
import org.xwiki.test.junit5.mockito.InjectMockComponents;
import org.xwiki.test.junit5.mockito.MockComponent;

import com.xwiki.office365.configuration.Office365Configuration;
import com.xwiki.office365.internal.auth.Office365Authenticator;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.mockito.ArgumentMatchers.any;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.never;
import static org.mockito.Mockito.times;
import static org.mockito.Mockito.verify;
import static org.mockito.Mockito.verifyNoInteractions;
import static org.mockito.Mockito.when;

/**
 * Unit tests for {@link GraphApiClient}.
 *
 * @version $Id$
 */
@ComponentTest
class GraphApiClientTest
{
    private static final String ME_URL = "https://graph.microsoft.com/v1.0/me";

    @RegisterExtension
    private LogCaptureExtension logCapture = new LogCaptureExtension(LogLevel.WARN);

    @InjectMockComponents
    private GraphApiClient client;

    @MockComponent
    private Office365Authenticator authenticator;

    @MockComponent
    private Office365Configuration configuration;

    private final HttpClient httpClient = mock(HttpClient.class);

    @BeforeEach
    void setUp()
    {
        // The HTTP client is created by the component, so replace it to never reach the Graph API.
        ReflectionUtils.setFieldValue(this.client, "httpClient", this.httpClient);
        when(this.authenticator.isAuthenticated()).thenReturn(true);
        when(this.authenticator.getAccessToken()).thenReturn("token");
    }

    @Test
    void get()
    {
        respond(200, "{\"displayName\": \"Alice\"}");

        assertEquals(Map.of("displayName", "Alice"), this.client.get(ME_URL));

        HttpRequest request = getRequests(1).get(0);
        assertEquals(ME_URL, request.uri().toString());
        assertEquals(List.of("Bearer token"), request.headers().allValues("Authorization"));
        assertEquals("GET", request.method());
    }

    @Test
    void getWhenNotAuthenticated()
    {
        when(this.authenticator.isAuthenticated()).thenReturn(false);

        assertEquals(error("Not authenticated on Microsoft 365"), this.client.get(ME_URL));

        when(this.authenticator.getError()).thenReturn("AADSTS65004: User declined to consent");
        assertEquals(error("AADSTS65004: User declined to consent"), this.client.get(ME_URL));

        verifyNoInteractions(this.httpClient);
        verify(this.authenticator, never()).authenticate();
    }

    @Test
    void getWhenTokenCannotBeRefreshed()
    {
        when(this.authenticator.getAccessToken()).thenReturn(null);

        assertEquals(error("Not authenticated on Microsoft 365"), this.client.get(ME_URL));

        verifyNoInteractions(this.httpClient);
        verify(this.authenticator).clearAuthentication();
        verify(this.authenticator).authenticate();
    }

    @Test
    void getOutsideGraphAPI()
    {
        assertEquals(error("Only Microsoft Graph API URLs are allowed"),
            this.client.get("https://graph.microsoft.com.example.com/v1.0/me"));

        verifyNoInteractions(this.httpClient);
        assertEquals("Refusing to query a URL outside of the Graph API: "
            + "[https://graph.microsoft.com.example.com/v1.0/me]", this.logCapture.getMessage(0));
    }

    @Test
    void getWithRejectedToken()
    {
        Map<String, Object> rejected = Map.of("error",
            Map.of("code", "InvalidAuthenticationToken", "message", "Access token has expired"));
        respond(401, "{\"error\": {\"code\": \"InvalidAuthenticationToken\", "
            + "\"message\": \"Access token has expired\"}}");

        assertEquals(rejected, this.client.get(ME_URL));

        verify(this.authenticator).clearAuthentication();
        verify(this.authenticator).authenticate();
    }

    @Test
    void getWithGraphAPIError()
    {
        respond(404, "{\"error\": {\"code\": \"itemNotFound\", \"message\": \"Not found\"}}");

        assertEquals(Map.of("error", Map.of("code", "itemNotFound", "message", "Not found")),
            this.client.get(ME_URL));

        verify(this.authenticator, never()).clearAuthentication();
    }

    @Test
    void getWithInvalidResponse()
    {
        respond(502, "<html>Bad Gateway</html>");

        assertEquals(error("Unexpected response from Microsoft Graph (HTTP 502)"), this.client.get(ME_URL));
    }

    @Test
    void getWithConnectionFailure()
    {
        when(this.httpClient.sendAsync(any(), any()))
            .thenReturn(CompletableFuture.failedFuture(new IOException("Connection refused")));

        assertEquals(error("IOException: Connection refused"), this.client.get(ME_URL));
    }

    @Test
    void searchSitesForText()
    {
        Map<String, String> sites = new LinkedHashMap<>();
        sites.put("Site A", "site-a-id");
        sites.put("Site B", "site-b-id");
        when(this.configuration.getSites()).thenReturn(sites);
        respond(200, "{\"value\": []}");

        Map<String, Map<String, Object>> results = this.client.searchSitesForText("it's a test");

        assertEquals(List.of("", "Site A", "Site B"), List.copyOf(results.keySet()));
        assertEquals(Map.of("value", List.of()), results.get("Site B"));
        assertEquals(List.of(
            "https://graph.microsoft.com/v1.0/me/drive/search(q='it%27%27s%20a%20test')",
            "https://graph.microsoft.com/v1.0/sites/site-a-id/drive/search(q='it%27%27s%20a%20test')",
            "https://graph.microsoft.com/v1.0/sites/site-b-id/drive/search(q='it%27%27s%20a%20test')"),
            getRequests(3).stream().map(request -> request.uri().toString()).collect(Collectors.toList()));
    }

    @Test
    void getDriveItem()
    {
        when(this.configuration.getSites()).thenReturn(Map.of("Site A", "site-a-id"));
        respond(200, "{\"id\": \"item/id\"}");

        assertEquals(Map.of("id", "item/id"), this.client.getDriveItem("", "item/id"));
        assertEquals(Map.of("id", "item/id"), this.client.getDriveItem("Site A", "item/id"));

        assertEquals(List.of("https://graph.microsoft.com/v1.0/me/drive/items/item%2Fid",
            "https://graph.microsoft.com/v1.0/sites/site-a-id/drive/items/item%2Fid"),
            getRequests(2).stream().map(request -> request.uri().toString()).collect(Collectors.toList()));
    }

    @Test
    void getDriveItemFromUnknownSite()
    {
        Map<String, Object> unknown = error("Unknown SharePoint site or document");

        assertEquals(unknown, this.client.getDriveItem("Unknown", "item-id"));
        assertEquals(unknown, this.client.getDriveItem("", ""));

        verifyNoInteractions(this.httpClient);
    }

    @SuppressWarnings("unchecked")
    private void respond(int status, String body)
    {
        HttpResponse<Object> response = mock(HttpResponse.class);
        when(response.statusCode()).thenReturn(status);
        when(response.body()).thenReturn(body);
        when(this.httpClient.sendAsync(any(), any())).thenReturn(CompletableFuture.completedFuture(response));
    }

    private List<HttpRequest> getRequests(int count)
    {
        ArgumentCaptor<HttpRequest> requests = ArgumentCaptor.forClass(HttpRequest.class);
        verify(this.httpClient, times(count)).sendAsync(requests.capture(), any());
        return requests.getAllValues();
    }

    private static Map<String, Object> error(String message)
    {
        return Map.of("error", Map.of("message", message));
    }
}
