export type AuthMode = "oauth-delegated" | "application";

export interface SecretRefLike {
  source: string;
  provider?: string;
  id: string;
}

export interface Outlook365WebhookConfig {
  clientStateRef?: SecretRefLike | string;
  publicBaseUrl?: string;
}

export interface Outlook365AccountConfig {
  enabled?: boolean;
  tenantId: string;
  clientId: string;
  authMode: AuthMode;
  clientSecretRef?: SecretRefLike | string;
  refreshTokenRef?: SecretRefLike | string;
  mailboxes?: string[];
  folders?: string[];
  scopes?: string[];
  webhook?: Outlook365WebhookConfig;
}

export interface Outlook365PluginConfig {
  accounts?: Record<string, Outlook365AccountConfig>;
}

export interface NormalizedMailEvent {
  source: "outlook365";
  tenantId: string;
  accountId: string;
  eventId: string;
  eventType: string;
  occurredAt: string;
  threadId?: string;
  subjectId: string;
  correlationId?: string;
  payload: Record<string, unknown>;
}

export interface PluginRegistrationApi {
  registerHttpRoute(route: {
    method: "GET" | "POST";
    path: string;
    description: string;
    handlerName: string;
  }): void;
  registerService(service: {
    id: string;
    description: string;
    schedule: string;
    handlerName: string;
  }): void;
  log(message: string, data?: Record<string, unknown>): void;
}

