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

import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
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
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.mockito.Mockito.when;

/**
 * Page test for {@code Office365.DocumentList}, which is written in Groovy.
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
class DocumentListPageTest extends PageTest
{
    private static final DocumentReference DOCUMENT_LIST =
        new DocumentReference("xwiki", "Office365", "DocumentList");

    private Office365ScriptService office365;

    @BeforeEach
    void setUp() throws Exception
    {
        this.office365 = this.componentManager.registerMockComponent(ScriptService.class, "office365",
            Office365ScriptService.class, false);
        when(this.office365.authenticate()).thenReturn(true);
    }

    @Test
    void searchDocuments() throws Exception
    {
        Map<String, Map<String, Object>> results = new LinkedHashMap<>();
        results.put("", Map.of("value", List.of(
            Map.of("name", "**Report**.docx", "webUrl", "https://example.com/Report.docx?action=default"),
            Map.of("name", "Other.docx", "webUrl", "https://example.com/Other.docx?action=default"))));
        results.put("Site A", Map.of("error", Map.of("message", "Access **denied**")));
        when(this.office365.searchSitesForText("\"report\"")).thenReturn(results);
        this.request.put("text", "\"report\"");

        Document document = renderHTMLPage(DOCUMENT_LIST);

        assertEquals("\"report\"", document.selectFirst("input[name=text]").val());
        List<Element> items = document.select("li");
        assertEquals(2, items.size());
        assertThat(items.get(0).text(), containsString("**Report**.docx"));
        assertEquals("https://example.com/Report.docx?action=default",
            items.get(0).select("a").last().attr("href"));
        assertThat(document.select(".errormessage").text(), containsString("Access **denied**"));
        assertTrue(document.select("iframe").isEmpty());

        // Embed the second document.
        this.request.put("counter", "2");
        document = renderHTMLPage(DOCUMENT_LIST);

        assertEquals("https://example.com/Other.docx?action=embedview", document.selectFirst("iframe").attr("src"));
    }

    @Test
    void defaultSearch() throws Exception
    {
        when(this.office365.searchSitesForText("xwiki")).thenReturn(Map.of("", Map.of("value", List.of())));

        Document document = renderHTMLPage(DOCUMENT_LIST);

        assertEquals("xwiki", document.selectFirst("input[name=text]").val());
        assertTrue(document.select("li").isEmpty());
    }
}
