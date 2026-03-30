import { acquireApplicationAccessToken, refreshDelegatedAccessToken } from "./auth.js";
import { getAccountConfig } from "./config.js";
import { getPluginConfig, getAccountTokenState, setAccountTokenState } from "./state.js";

export async function getAccessToken(accountId: string): Promise<string> {
  const current = getAccountTokenState(accountId);

  if (current && current.accessTokenExpiresAt > Date.now() + 60_000) {
    return current.accessToken;
  }

  const config = getPluginConfig();
  const account = getAccountConfig(config, accountId);
  if (!account) {
    throw new Error(`Account ${accountId} is not configured`);
  }

  const tokenResponse =
    account.authMode === "application"
      ? await acquireApplicationAccessToken(accountId)
      : current?.refreshToken
        ? await refreshDelegatedAccessToken({
            accountId,
            refreshToken: current.refreshToken,
          })
        : (() => {
            throw new Error(`No refresh token available for account ${accountId}`);
          })();

  setAccountTokenState(accountId, {
    accessToken: tokenResponse.access_token,
    tokenType: tokenResponse.token_type,
    accessTokenExpiresAt: Date.now() + tokenResponse.expires_in * 1000,
    refreshToken: tokenResponse.refresh_token || current?.refreshToken,
    grantedScopes: tokenResponse.scope ? tokenResponse.scope.split(" ") : current?.grantedScopes || [],
  });

  return tokenResponse.access_token;
}

