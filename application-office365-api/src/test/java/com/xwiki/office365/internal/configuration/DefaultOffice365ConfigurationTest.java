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
package com.xwiki.office365.internal.configuration;

import java.util.Map;

import javax.inject.Named;

import org.junit.jupiter.api.Test;
import org.xwiki.configuration.ConfigurationSource;
import org.xwiki.test.junit5.mockito.ComponentTest;
import org.xwiki.test.junit5.mockito.InjectMockComponents;
import org.xwiki.test.junit5.mockito.MockComponent;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.mockito.Mockito.when;

/**
 * Unit tests for {@link DefaultOffice365Configuration}.
 *
 * @version $Id$
 */
@ComponentTest
class DefaultOffice365ConfigurationTest
{
    @InjectMockComponents
    private DefaultOffice365Configuration configuration;

    @MockComponent
    @Named("office365")
    private ConfigurationSource wikiConfiguration;

    @MockComponent
    @Named("xwikiproperties")
    private ConfigurationSource xwikiProperties;

    @Test
    void credentialsFromWikiOrXWikiProperties()
    {
        when(this.xwikiProperties.getProperty("office365.tenant", "")).thenReturn("properties-tenant");
        when(this.xwikiProperties.getProperty("office365.clientid", "")).thenReturn("properties-client");
        when(this.xwikiProperties.getProperty("office365.secret", "")).thenReturn("");
        // The wiki configuration wins.
        when(this.wikiConfiguration.getProperty("tenant", "properties-tenant")).thenReturn(" wiki-tenant ");
        // Not set in the wiki, so the xwiki.properties value is used.
        when(this.wikiConfiguration.getProperty("clientid", "properties-client")).thenReturn("properties-client");
        when(this.wikiConfiguration.getProperty("secret", "")).thenReturn("");

        assertEquals("wiki-tenant", this.configuration.getTenant());
        assertEquals("properties-client", this.configuration.getClientId());
        assertEquals("", this.configuration.getSecret());
    }

    @Test
    void getSites()
    {
        when(this.wikiConfiguration.getProperty("sites", "")).thenReturn("Site A = site-a-id\n\ninvalid\n"
            + "a=b=c\nSite B=site-b-id\r\n");

        assertEquals(Map.of("Site A", "site-a-id", "Site B", "site-b-id"), this.configuration.getSites());
    }

    @Test
    void isSearchExtensionActive()
    {
        when(this.wikiConfiguration.getProperty("activateSearchExtension", false)).thenReturn(false);
        assertFalse(this.configuration.isSearchExtensionActive());

        when(this.wikiConfiguration.getProperty("activateSearchExtension", false)).thenReturn(true);
        assertTrue(this.configuration.isSearchExtensionActive());
    }
}
