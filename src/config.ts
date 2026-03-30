import { DEFAULT_GRAPH_SCOPES } from "./constants.js";
import { Outlook365AccountConfig, Outlook365PluginConfig } from "./types.js";

export function listAccountIds(config: Outlook365PluginConfig): string[] {
  return Object.keys(config.accounts || {});
}

export function getAccountConfig(
  config: Outlook365PluginConfig,
  accountId: string
): Outlook365AccountConfig | undefined {
  return config.accounts?.[accountId];
}

export function requireAccountConfig(
  config: Outlook365PluginConfig,
  accountId: string
): Outlook365AccountConfig {
  const account = getAccountConfig(config, accountId);
  if (!account) {
    throw new Error(`Outlook 365 account "${accountId}" is not configured`);
  }
  return account;
}

export function resolveScopes(account: Outlook365AccountConfig): string[] {
  return account.scopes && account.scopes.length > 0 ? account.scopes : DEFAULT_GRAPH_SCOPES;
}

export function resolvePrimaryMailbox(account: Outlook365AccountConfig): string {
  return account.mailboxes?.[0] || "me";
}

