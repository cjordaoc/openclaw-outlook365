import { MICROSOFT_LOGIN_BASE_URL } from "./constants.js";
import { requireAccountConfig, resolveScopes } from "./config.js";
import { getPluginConfig } from "./state.js";
import { OAuthStartRequest, OAuthTokenResponse } from "./types.js";
import { createCodeChallenge, createCodeVerifier, createOpaqueId } from "./utils.js";

function buildTenantUrl(tenantId: string, path: string): string {
  return `${MICROSOFT_LOGIN_BASE_URL}/${tenantId}/oauth2/v2.0/${path}`;
}

function buildFormBody(values: Record<string, string>): URLSearchParams {
  const body = new URLSearchParams();
  for (const [key, value] of Object.entries(values)) {
    body.set(key, value);
  }
  return body;
}

export function beginOAuthAuthorization(request: OAuthStartRequest): {
  state: string;
  codeVerifier: string;
  authorizationUrl: string;
} {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, request.accountId);
  const state = createOpaqueId(18);
  const codeVerifier = createCodeVerifier();
  const codeChallenge = createCodeChallenge(codeVerifier);
  const url = new URL(buildTenantUrl(account.tenantId, "authorize"));

  url.searchParams.set("client_id", account.clientId);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("redirect_uri", request.redirectUri);
  url.searchParams.set("response_mode", "query");
  url.searchParams.set("scope", resolveScopes(account).join(" "));
  url.searchParams.set("state", state);
  url.searchParams.set("code_challenge", codeChallenge);
  url.searchParams.set("code_challenge_method", "S256");

  return {
    state,
    codeVerifier,
    authorizationUrl: url.toString(),
  };
}

export async function exchangeAuthorizationCode(params: {
  accountId: string;
  code: string;
  codeVerifier: string;
  redirectUri: string;
}): Promise<OAuthTokenResponse> {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, params.accountId);
  const tokenUrl = buildTenantUrl(account.tenantId, "token");
  const body = buildFormBody({
    client_id: account.clientId,
    grant_type: "authorization_code",
    code: params.code,
    redirect_uri: params.redirectUri,
    code_verifier: params.codeVerifier,
    scope: resolveScopes(account).join(" "),
  });

  if (account.authMode === "application") {
    throw new Error("authorization_code flow is not valid for application auth mode");
  }

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
    },
    body,
  });

  if (!response.ok) {
    throw new Error(`Microsoft token exchange failed with status ${response.status}`);
  }

  return (await response.json()) as OAuthTokenResponse;
}

export async function refreshDelegatedAccessToken(params: {
  accountId: string;
  refreshToken: string;
}): Promise<OAuthTokenResponse> {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, params.accountId);
  const tokenUrl = buildTenantUrl(account.tenantId, "token");
  const body = buildFormBody({
    client_id: account.clientId,
    grant_type: "refresh_token",
    refresh_token: params.refreshToken,
    scope: resolveScopes(account).join(" "),
  });

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
    },
    body,
  });

  if (!response.ok) {
    throw new Error(`Microsoft token refresh failed with status ${response.status}`);
  }

  return (await response.json()) as OAuthTokenResponse;
}

export async function acquireApplicationAccessToken(accountId: string): Promise<OAuthTokenResponse> {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, accountId);

  if (account.authMode !== "application") {
    throw new Error("application token flow requested for non-application auth mode");
  }

  if (typeof account.clientSecretRef !== "string") {
    throw new Error(
      "application auth mode currently expects a direct clientSecretRef string in this scaffold"
    );
  }

  const tokenUrl = buildTenantUrl(account.tenantId, "token");
  const body = buildFormBody({
    client_id: account.clientId,
    client_secret: account.clientSecretRef,
    grant_type: "client_credentials",
    scope: "https://graph.microsoft.com/.default",
  });

  const response = await fetch(tokenUrl, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
    },
    body,
  });

  if (!response.ok) {
    throw new Error(`Microsoft client credentials flow failed with status ${response.status}`);
  }

  return (await response.json()) as OAuthTokenResponse;
}

