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

export interface Outlook365TriggerFilters {
  fromAddresses?: string[];
  fromDomains?: string[];
  subjectPrefixes?: string[];
  subjectIncludes?: string[];
  subjectRegex?: string;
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
  filters?: Outlook365TriggerFilters;
  scopes?: string[];
  webhook?: Outlook365WebhookConfig;
}

export interface Outlook365PluginConfig {
  accounts?: Record<string, Outlook365AccountConfig>;
}

export interface OAuthStartRequest {
  accountId: string;
  redirectUri: string;
}

export interface OAuthCallbackRequest {
  code: string;
  state: string;
  redirectUri: string;
}

export interface OAuthStateRecord {
  state: string;
  accountId: string;
  codeVerifier: string;
  redirectUri: string;
  createdAt: number;
}

export interface OAuthTokenResponse {
  access_token: string;
  token_type: string;
  expires_in: number;
  refresh_token?: string;
  scope?: string;
}

export interface AccountTokenState {
  accessToken: string;
  accessTokenExpiresAt: number;
  refreshToken?: string;
  grantedScopes: string[];
  tokenType: string;
}

export interface GraphSubscriptionRecord {
  subscriptionId: string;
  accountId: string;
  mailbox: string;
  resource: string;
  expiresAt: string;
  clientState: string;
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

export interface GraphNotification {
  subscriptionId: string;
  changeType?: string;
  clientState?: string;
  resource?: string;
  resourceData?: {
    id?: string;
    "@odata.type"?: string;
  };
  tenantId?: string;
}

export interface GraphWebhookEnvelope {
  value: GraphNotification[];
}

export interface GraphMessage {
  id: string;
  conversationId?: string;
  internetMessageId?: string;
  subject?: string;
  receivedDateTime?: string;
  from?: {
    emailAddress?: {
      address?: string;
      name?: string;
    };
  };
  bodyPreview?: string;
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

export interface SetupAdapter {
  inspect(config: Outlook365PluginConfig): {
    configuredAccounts: string[];
    missingAccounts: string[];
  };
  getNextSteps(): string[];
}

export interface HttpRouteContext {
  method: "GET" | "POST";
  path: string;
  query: URLSearchParams;
  body?: string;
  headers: Record<string, string | undefined>;
}

export interface HttpRouteResult {
  status: number;
  headers?: Record<string, string>;
  body?: string;
}

export interface ServiceContext {
  now: Date;
}

export interface PluginRegistrationHooks {
  handlers: Record<string, (context: HttpRouteContext) => Promise<HttpRouteResult>>;
  services: Record<string, (context: ServiceContext) => Promise<void>>;
}
