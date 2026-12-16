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
package com.xwiki.office365.internal.auth;

import java.util.HashMap;
import java.util.Map;

import javax.inject.Provider;
import javax.servlet.http.HttpSession;

import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.mockito.ArgumentCaptor;
import org.mockito.Mock;
import org.xwiki.context.Execution;
import org.xwiki.context.ExecutionContext;
import org.xwiki.model.reference.DocumentReference;
import org.xwiki.test.junit5.mockito.ComponentTest;
import org.xwiki.test.junit5.mockito.InjectMockComponents;
import org.xwiki.test.junit5.mockito.MockComponent;
import org.xwiki.url.URLSecurityManager;

import com.xpn.xwiki.XWiki;
import com.xpn.xwiki.XWikiContext;
import com.xpn.xwiki.web.XWikiRequest;
import com.xpn.xwiki.web.XWikiResponse;
import com.xwiki.office365.configuration.Office365Configuration;

import static org.hamcrest.MatcherAssert.assertThat;
import static org.hamcrest.Matchers.containsString;
import static org.hamcrest.Matchers.startsWith;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.mockito.ArgumentMatchers.any;
import static org.mockito.ArgumentMatchers.anyString;
import static org.mockito.Mockito.doAnswer;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.never;
import static org.mockito.Mockito.verify;
import static org.mockito.Mockito.when;

/**
 * Unit tests for {@link Office365Authenticator}. Only the steps that don't reach Microsoft Entra ID are tested: the
 * token exchange and refresh need a (fake) identity provider.
 *
 * @version $Id$
 */
@ComponentTest
class Office365AuthenticatorTest
{
    private static final String SESSION_DATA = "office365.auth";

    private static final String SESSION_STATE = "office365.auth.state";

    private static final String SESSION_REDIRECT = "office365.auth.redirect";

    private static final String REDIRECT_URI = "https://wiki.example.com/xwiki/bin/view/Office365/OAuth";

    @InjectMockComponents
    private Office365Authenticator authenticator;

    @MockComponent
    private Provider<XWikiContext> contextProvider;

    @MockComponent
    private Office365Configuration configuration;

    @MockComponent
    private Execution execution;

    @Mock
    private XWikiContext xcontext;

    @Mock
    private XWikiRequest request;

    @Mock
    private XWikiResponse response;

    private final ExecutionContext executionContext = new ExecutionContext();

    private final Map<String, Object> sessionAttributes = new HashMap<>();

    @BeforeEach
    void setUp() throws Exception
    {
        when(this.contextProvider.get()).thenReturn(this.xcontext);
        when(this.xcontext.getRequest()).thenReturn(this.request);
        when(this.xcontext.getResponse()).thenReturn(this.response);
        when(this.xcontext.getWikiId()).thenReturn("xwiki");
        XWiki xwiki = mock(XWiki.class);
        when(this.xcontext.getWiki()).thenReturn(xwiki);
        when(xwiki.getExternalURL(new DocumentReference("xwiki", "Office365", "OAuth"), "view", null, null,
            this.xcontext)).thenReturn(REDIRECT_URI);
        when(this.execution.getContext()).thenReturn(this.executionContext);

        HttpSession session = mock(HttpSession.class);
        when(this.request.getSession()).thenReturn(session);
        when(this.request.getSession(false)).thenReturn(session);
        when(session.getAttribute(anyString()))
            .then(invocation -> this.sessionAttributes.get(invocation.getArgument(0)));
        doAnswer(invocation -> this.sessionAttributes.put(invocation.getArgument(0), invocation.getArgument(1)))
            .when(session).setAttribute(anyString(), any());
        doAnswer(invocation -> this.sessionAttributes.remove(invocation.getArgument(0))).when(session)
            .removeAttribute(anyString());

        when(this.request.getMethod()).thenReturn("GET");
        when(this.request.getScheme()).thenReturn("https");
        when(this.request.getServerName()).thenReturn("wiki.example.com");
        when(this.request.getServerPort()).thenReturn(8080);
        when(this.request.getRequestURI()).thenReturn("/xwiki/bin/view/Space/Page");
    }

    @Test
    void authenticateWithoutRequest()
    {
        when(this.xcontext.getRequest()).thenReturn(null);

        assertFalse(this.authenticator.authenticate());
        assertFalse(this.authenticator.isAuthenticated());
        assertNull(this.authenticator.getError());
        assertNull(this.authenticator.getAccessToken());
    }

    @Test
    void redirectToAuthorization() throws Exception
    {
        configure();
        when(this.request.getQueryString()).thenReturn("clearAuth=1");
        when(this.request.getParameter("clearAuth")).thenReturn("1");

        assertFalse(this.authenticator.authenticate());

        ArgumentCaptor<String> url = ArgumentCaptor.forClass(String.class);
        verify(this.response).sendRedirect(url.capture());
        assertThat(url.getValue(), startsWith("https://login.microsoftonline.com/tenant-id/oauth2/v2.0/authorize?"));
        assertThat(url.getValue(), containsString("client_id=client-id"));
        assertThat(url.getValue(), containsString("response_mode=form_post"));
        assertThat(url.getValue(), containsString("state=" + this.sessionAttributes.get(SESSION_STATE)));
        assertThat(url.getValue(), containsString("redirect_uri=https%3A%2F%2Fwiki.example.com%2Fxwiki%2Fbin%2Fview"
            + "%2FOffice365%2FOAuth"));
        // Coming back to the page must not clear the authentication again.
        assertEquals("https://wiki.example.com:8080/xwiki/bin/view/Space/Page?",
            this.sessionAttributes.get(SESSION_REDIRECT));
        assertEquals(true,
            this.executionContext.getProperty(URLSecurityManager.BYPASS_DOMAIN_SECURITY_CHECK_CONTEXT_PROPERTY));
        // The redirect counts as a failed attempt, to prevent redirect loops, but it's not an error.
        assertEquals(1, getSessionData().getFailedAttempts());
        assertNull(this.authenticator.getError());
    }

    @Test
    void authenticateAgainAfterRedirectInSameRequest() throws Exception
    {
        configure();
        assertFalse(this.authenticator.authenticate());
        Object state = this.sessionAttributes.get(SESSION_STATE);

        // E.g. a second macro on the same page: the pending authorization must be left untouched.
        assertFalse(this.authenticator.authenticate());

        verify(this.response).sendRedirect(anyString());
        assertEquals(state, this.sessionAttributes.get(SESSION_STATE));
        assertEquals(1, getSessionData().getFailedAttempts());
    }

    @Test
    void noRedirect() throws Exception
    {
        configure();
        when(this.request.getParameter("noredirect")).thenReturn("1");

        assertFalse(this.authenticator.authenticate());

        verify(this.response, never()).sendRedirect(anyString());
        assertEquals(1, getSessionData().getFailedAttempts());
    }

    @Test
    void notConfigured() throws Exception
    {
        when(this.configuration.getTenant()).thenReturn("");

        assertFalse(this.authenticator.authenticate());

        verify(this.response, never()).sendRedirect(anyString());
        assertEquals("IllegalStateException: The Office365 tenant, client id and secret must be configured",
            this.authenticator.getError());
    }

    @Test
    void tooManyFailedAttempts() throws Exception
    {
        configure();
        when(this.request.getParameter("noredirect")).thenReturn("1");
        for (int i = 0; i < 4; i++) {
            newRequest();
            assertFalse(this.authenticator.authenticate());
        }
        when(this.request.getParameter("noredirect")).thenReturn(null);

        // The authentication stops, without redirecting anymore.
        newRequest();
        assertFalse(this.authenticator.authenticate());
        verify(this.response, never()).sendRedirect(anyString());
        assertEquals("Too many failed authentication attempts", this.authenticator.getError());

        // Even with a token cache.
        getSessionData().setTokenCache("{}");
        assertFalse(this.authenticator.isAuthenticated());

        // Until the authentication is cleared.
        when(this.request.getParameter("clearAuth")).thenReturn("1");
        newRequest();
        assertFalse(this.authenticator.authenticate());
        verify(this.response).sendRedirect(anyString());
        assertEquals(1, getSessionData().getFailedAttempts());
        assertNull(getSessionData().getTokenCache());
    }

    @Test
    void authenticated() throws Exception
    {
        Office365SessionData data = new Office365SessionData();
        data.setTokenCache("{}");
        this.sessionAttributes.put(SESSION_DATA, data);

        assertTrue(this.authenticator.authenticate());
        assertTrue(this.authenticator.isAuthenticated());
        verify(this.response, never()).sendRedirect(anyString());

        this.authenticator.clearAuthentication();
        assertFalse(this.authenticator.isAuthenticated());
    }

    @Test
    void authorizationError()
    {
        when(this.request.getMethod()).thenReturn("POST");
        when(this.request.getParameterMap()).thenReturn(Map.of("error", new String[] {"access_denied"}));
        when(this.request.getParameter("error")).thenReturn("access_denied");
        when(this.request.getParameter("error_description")).thenReturn("AADSTS65004: User declined to consent");
        when(this.request.getParameter("state")).thenReturn("state");
        this.sessionAttributes.put(SESSION_STATE, "state");

        assertFalse(this.authenticator.authenticate());

        assertEquals("AADSTS65004: User declined to consent", this.authenticator.getError());
        assertEquals(1, getSessionData().getFailedAttempts());
        // The state can't be reused.
        assertNull(this.sessionAttributes.get(SESSION_STATE));
    }

    @Test
    void authorizationResponseWithUnexpectedState()
    {
        when(this.request.getMethod()).thenReturn("POST");
        when(this.request.getParameterMap()).thenReturn(Map.of("code", new String[] {"code"}));
        when(this.request.getParameter("code")).thenReturn("code");
        when(this.request.getParameter("state")).thenReturn("forged");
        this.sessionAttributes.put(SESSION_STATE, "state");

        assertFalse(this.authenticator.authenticate());

        assertIgnored();
    }

    @Test
    void authorizationErrorWithUnexpectedState()
    {
        when(this.request.getMethod()).thenReturn("POST");
        when(this.request.getParameterMap()).thenReturn(Map.of("error", new String[] {"access_denied"}));
        when(this.request.getParameter("error")).thenReturn("access_denied");
        when(this.request.getParameter("error_description")).thenReturn("Sign in again at https://example.com");
        this.sessionAttributes.put(SESSION_STATE, "state");

        // Not even once too many.
        for (int i = 0; i < 5; i++) {
            assertFalse(this.authenticator.authenticate());
        }

        assertIgnored();
    }

    /**
     * Check that an authorization response that doesn't match the pending authorization request was ignored.
     */
    private void assertIgnored()
    {
        assertFalse(this.authenticator.isAuthenticated());
        assertNull(this.authenticator.getError());
        assertNull(getSessionData());
        // The pending authorization request can still be completed.
        assertEquals("state", this.sessionAttributes.get(SESSION_STATE));
    }

    @Test
    void getAccessTokenFromExecutionContext()
    {
        this.executionContext.newProperty("office365.auth.accessToken").initial("token").declare();

        assertEquals("token", this.authenticator.getAccessToken());

        this.authenticator.clearAuthentication();
        assertNull(this.authenticator.getAccessToken());
    }

    @Test
    void getAccessTokenWithoutAccount()
    {
        configure();
        Office365SessionData data = new Office365SessionData();
        data.setTokenCache("{}");
        this.sessionAttributes.put(SESSION_DATA, data);

        assertNull(this.authenticator.getAccessToken());
    }

    private void configure()
    {
        when(this.configuration.getTenant()).thenReturn("tenant-id");
        when(this.configuration.getClientId()).thenReturn("client-id");
        when(this.configuration.getSecret()).thenReturn("secret");
    }

    /**
     * Start a new request in the same session.
     */
    private void newRequest()
    {
        this.executionContext.removeProperty("office365.auth.authorizationStarted");
    }

    private Office365SessionData getSessionData()
    {
        return (Office365SessionData) this.sessionAttributes.get(SESSION_DATA);
    }
}
