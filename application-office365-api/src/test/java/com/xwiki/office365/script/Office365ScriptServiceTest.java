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
package com.xwiki.office365.script;

import java.util.Map;

import org.junit.jupiter.api.Test;
import org.xwiki.security.authorization.AccessDeniedException;
import org.xwiki.security.authorization.ContextualAuthorizationManager;
import org.xwiki.security.authorization.Right;
import org.xwiki.test.junit5.mockito.ComponentTest;
import org.xwiki.test.junit5.mockito.InjectMockComponents;
import org.xwiki.test.junit5.mockito.MockComponent;

import com.xwiki.office365.configuration.Office365Configuration;
import com.xwiki.office365.internal.auth.Office365Authenticator;
import com.xwiki.office365.internal.graph.GraphApiClient;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.mockito.Mockito.doThrow;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.verifyNoInteractions;
import static org.mockito.Mockito.when;

/**
 * Unit tests for {@link Office365ScriptService}.
 *
 * @version $Id$
 */
@ComponentTest
class Office365ScriptServiceTest
{
    private static final String URL = "https://graph.microsoft.com/v1.0/me";

    @InjectMockComponents
    private Office365ScriptService scriptService;

    @MockComponent
    private Office365Authenticator authenticator;

    @MockComponent
    private GraphApiClient graphApiClient;

    @MockComponent
    private Office365Configuration configuration;

    @MockComponent
    private ContextualAuthorizationManager authorization;

    @Test
    void graphApiData() throws Exception
    {
        Map<String, Object> data = Map.of("value", "data");
        Map<String, Map<String, Object>> results = Map.of("", data);
        when(this.graphApiClient.get(URL)).thenReturn(data);
        when(this.graphApiClient.searchSitesForText("query")).thenReturn(results);
        when(this.graphApiClient.getDriveItem("site", "item")).thenReturn(data);

        assertEquals(data, this.scriptService.getGraphApiData(URL));
        assertEquals(results, this.scriptService.searchSitesForText("query"));
        assertEquals(data, this.scriptService.getDriveItem("site", "item"));
    }

    @Test
    void graphApiDataWithoutProgrammingRights() throws Exception
    {
        doThrow(mock(AccessDeniedException.class)).when(this.authorization).checkAccess(Right.PROGRAM);

        assertThrows(AccessDeniedException.class, () -> this.scriptService.getGraphApiData(URL));
        assertThrows(AccessDeniedException.class, () -> this.scriptService.searchSitesForText("query"));
        assertThrows(AccessDeniedException.class, () -> this.scriptService.getDriveItem("site", "item"));
        verifyNoInteractions(this.graphApiClient);
    }

    @Test
    void authentication()
    {
        when(this.authenticator.authenticate()).thenReturn(true);
        when(this.authenticator.getError()).thenReturn("error");
        when(this.configuration.isSearchExtensionActive()).thenReturn(true);

        assertTrue(this.scriptService.authenticate());
        assertEquals("error", this.scriptService.getAuthenticationError());
        assertTrue(this.scriptService.isSearchExtensionActive());
    }
}
