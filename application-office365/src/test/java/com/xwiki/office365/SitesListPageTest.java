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
package com.xwiki.office365;

import java.util.List;
import java.util.Map;

import org.jsoup.nodes.Document;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.xwiki.groovy.internal.DefaultGroovyConfiguration;
import org.xwiki.groovy.internal.GroovyScriptEngineFactory;
import org.xwiki.model.reference.DocumentReference;
import org.xwiki.rendering.RenderingScriptServiceComponentList;
import org.xwiki.rendering.internal.configuration.DefaultRenderingConfigurationComponentList;
import org.xwiki.rendering.internal.macro.groovy.GroovyMacro;
import org.xwiki.rendering.internal.macro.message.ErrorMessageMacro;
import org.xwiki.rendering.internal.macro.message.WarningMessageMacro;
import org.xwiki.script.service.ScriptService;
import org.xwiki.test.annotation.ComponentList;
import org.xwiki.test.page.HTML50ComponentList;
import org.xwiki.test.page.PageTest;
import org.xwiki.test.page.XWikiSyntax21ComponentList;

import com.xwiki.office365.script.Office365ScriptService;

import static org.hamcrest.MatcherAssert.assertThat;
import static org.hamcrest.Matchers.containsString;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.mockito.Mockito.when;

/**
 * Page test for {@code Office365.SitesList}, which is written in Groovy.
 *
 * @version $Id$
 */
@HTML50ComponentList
@XWikiSyntax21ComponentList
@RenderingScriptServiceComponentList
@DefaultRenderingConfigurationComponentList
@ComponentList({
    GroovyMacro.class,
    GroovyScriptEngineFactory.class,
    DefaultGroovyConfiguration.class,
    ErrorMessageMacro.class,
    WarningMessageMacro.class
})
class SitesListPageTest extends PageTest
{
    private static final DocumentReference SITES_LIST = new DocumentReference("xwiki", "Office365", "SitesList");

    private static final String SEARCH_URL = "https://graph.microsoft.com/v1.0/sites?search=site";

    private Office365ScriptService office365;

    @BeforeEach
    void setUp() throws Exception
    {
        this.office365 = this.componentManager.registerMockComponent(ScriptService.class, "office365",
            Office365ScriptService.class, false);
    }

    @Test
    void listSites() throws Exception
    {
        when(this.office365.authenticate()).thenReturn(true);
        when(this.office365.getGraphApiData(SEARCH_URL)).thenReturn(Map.of("value",
            List.of(Map.of("name", "Site A", "id", "site-a-id"), Map.of("name", "**Site B**", "id", "site-b-id"))));

        Document document = renderHTMLPage(SITES_LIST);

        assertEquals("Site A=site-a-id **Site B**=site-b-id", document.body().text());
        assertEquals(0, document.select("strong").size());
    }

    @Test
    void listSitesWithError() throws Exception
    {
        when(this.office365.authenticate()).thenReturn(true);
        when(this.office365.getGraphApiData(SEARCH_URL))
            .thenReturn(Map.of("error", Map.of("message", "Access **denied**")));

        Document document = renderHTMLPage(SITES_LIST);

        assertThat(document.select(".errormessage").text(), containsString("Access **denied**"));
    }

    @Test
    void notAuthenticated() throws Exception
    {
        when(this.office365.authenticate()).thenReturn(false);
        when(this.office365.getAuthenticationError()).thenReturn("AADSTS65004: User **declined** to consent");
        loadPage(new DocumentReference("xwiki", "Office365", "AuthenticationWarning"));

        Document document = renderHTMLPage(SITES_LIST);

        assertThat(document.select(".warningmessage").text(),
            containsString("AADSTS65004: User **declined** to consent"));
    }
}
