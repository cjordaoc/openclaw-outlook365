import {
  AccountTokenState,
  GraphSubscriptionRecord,
  OAuthStateRecord,
  Outlook365PluginConfig,
} from "./types.js";

const oauthStates = new Map<string, OAuthStateRecord>();
const tokenState = new Map<string, AccountTokenState>();
const subscriptions = new Map<string, GraphSubscriptionRecord>();
let cachedConfig: Outlook365PluginConfig = {};

export function setPluginConfig(config: Outlook365PluginConfig): void {
  cachedConfig = config;
}

export function getPluginConfig(): Outlook365PluginConfig {
  return cachedConfig;
}

export function saveOAuthState(record: OAuthStateRecord): void {
  oauthStates.set(record.state, record);
}

export function consumeOAuthState(state: string): OAuthStateRecord | undefined {
  const record = oauthStates.get(state);
  if (record) {
    oauthStates.delete(state);
  }
  return record;
}

export function setAccountTokenState(accountId: string, value: AccountTokenState): void {
  tokenState.set(accountId, value);
}

export function getAccountTokenState(accountId: string): AccountTokenState | undefined {
  return tokenState.get(accountId);
}

export function listAccountTokenStates(): Array<[string, AccountTokenState]> {
  return Array.from(tokenState.entries());
}

export function upsertSubscription(record: GraphSubscriptionRecord): void {
  subscriptions.set(record.subscriptionId, record);
}

export function listSubscriptions(): GraphSubscriptionRecord[] {
  return Array.from(subscriptions.values());
}

export function getSubscription(subscriptionId: string): GraphSubscriptionRecord | undefined {
  return subscriptions.get(subscriptionId);
}

export function removeSubscription(subscriptionId: string): void {
  subscriptions.delete(subscriptionId);
}

