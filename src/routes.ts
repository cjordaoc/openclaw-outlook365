import {
  OAUTH_STATE_TTL_MS,
  SUBSCRIPTION_RENEWAL_WINDOW_MS,
} from "./constants.js";
import { beginOAuthAuthorization, exchangeAuthorizationCode } from "./auth.js";
import { requireAccountConfig, resolvePrimaryMailbox } from "./config.js";
import { evaluateMessageFilters } from "./filters.js";
import { MicrosoftGraphClient } from "./graph-client.js";
import { getOutlook365Runtime } from "./runtime.js";
import {
  consumeOAuthState,
  getPluginConfig,
  getSubscription,
  saveOAuthState,
  setAccountTokenState,
  upsertSubscription,
} from "./state.js";
import {
  GraphWebhookEnvelope,
  HttpRouteContext,
  HttpRouteResult,
  NormalizedMailEvent,
} from "./types.js";
import { createOpaqueId, parseJson, toJson } from "./utils.js";
import { getAccessToken } from "./token-manager.js";

function okJson(body: Record<string, unknown>): HttpRouteResult {
  return {
    status: 200,
    headers: {
      "content-type": "application/json",
    },
    body: toJson(body),
  };
}

function badRequest(message: string): HttpRouteResult {
  return {
    status: 400,
    headers: {
      "content-type": "application/json",
    },
    body: toJson({ error: message }),
  };
}

export async function handleOAuthStart(context: HttpRouteContext): Promise<HttpRouteResult> {
  const accountId = context.query.get("accountId");
  const redirectUri = context.query.get("redirectUri");

  if (!accountId || !redirectUri) {
    return badRequest("accountId and redirectUri are required");
  }

  const authorization = beginOAuthAuthorization({
    accountId,
    redirectUri,
  });

  saveOAuthState({
    state: authorization.state,
    accountId,
    codeVerifier: authorization.codeVerifier,
    redirectUri,
    createdAt: Date.now(),
  });

  getOutlook365Runtime().log("oauth.started", {
    plugin: "outlook365",
    account_id: accountId,
  });

  return okJson({
    accountId,
    authorizationUrl: authorization.authorizationUrl,
    state: authorization.state,
  });
}

export async function handleOAuthCallback(context: HttpRouteContext): Promise<HttpRouteResult> {
  const code = context.query.get("code");
  const state = context.query.get("state");
  const redirectUri = context.query.get("redirectUri");

  if (!code || !state) {
    return badRequest("code and state are required");
  }

  const savedState = consumeOAuthState(state);
  if (!savedState) {
    return badRequest("oauth state is invalid or expired");
  }

  if (savedState.createdAt + OAUTH_STATE_TTL_MS < Date.now()) {
    return badRequest("oauth state expired");
  }

  const tokenResponse = await exchangeAuthorizationCode({
    accountId: savedState.accountId,
    code,
    codeVerifier: savedState.codeVerifier,
    redirectUri: redirectUri || savedState.redirectUri,
  });

  setAccountTokenState(savedState.accountId, {
    accessToken: tokenResponse.access_token,
    tokenType: tokenResponse.token_type,
    accessTokenExpiresAt: Date.now() + tokenResponse.expires_in * 1000,
    refreshToken: tokenResponse.refresh_token,
    grantedScopes: tokenResponse.scope ? tokenResponse.scope.split(" ") : [],
  });

  getOutlook365Runtime().log("oauth.completed", {
    plugin: "outlook365",
    account_id: savedState.accountId,
  });

  return {
    status: 200,
    headers: {
      "content-type": "text/html; charset=utf-8",
    },
    body: `<html><body><h1>Outlook 365 connected</h1><p>Account <strong>${savedState.accountId}</strong> was authorized successfully.</p></body></html>`,
  };
}

function resolveClientState(accountId: string): string {
  const account = requireAccountConfig(getPluginConfig(), accountId);
  const configured = account.webhook?.clientStateRef;

  if (typeof configured === "string" && configured.length > 0) {
    return configured;
  }

  return `ocw_${accountId}`;
}

export async function handleGraphWebhook(context: HttpRouteContext): Promise<HttpRouteResult> {
  const validationToken = context.query.get("validationToken");
  if (validationToken) {
    return {
      status: 200,
      headers: {
        "content-type": "text/plain",
      },
      body: validationToken,
    };
  }

  if (!context.body) {
    return badRequest("graph webhook body is required");
  }

  const envelope = parseJson<GraphWebhookEnvelope>(context.body);
  const normalizedEvents: NormalizedMailEvent[] = [];
  const filteredOut: Array<Record<string, unknown>> = [];

  for (const notification of envelope.value || []) {
    const subscription = notification.subscriptionId
      ? getSubscription(notification.subscriptionId)
      : undefined;

    if (!subscription) {
      getOutlook365Runtime().error("webhook.rejected", {
        reason: "unknown_subscription",
        subscription_id: notification.subscriptionId,
      });
      continue;
    }

    if (notification.clientState !== subscription.clientState) {
      getOutlook365Runtime().error("webhook.rejected", {
        reason: "client_state_mismatch",
        subscription_id: notification.subscriptionId,
      });
      continue;
    }

    const messageId = notification.resourceData?.id;
    let fetchedMessage: Record<string, unknown> | undefined;

    if (messageId) {
      try {
        fetchedMessage = await fetchMessageForNotification({
          accountId: subscription.accountId,
          messageId,
        });
      } catch (error: unknown) {
        getOutlook365Runtime().error("webhook.message_fetch_failed", {
          plugin: "outlook365",
          account_id: subscription.accountId,
          message_id: messageId,
          error: error instanceof Error ? error.message : "unknown_error",
        });
      }
    }

    const account = requireAccountConfig(getPluginConfig(), subscription.accountId);
    const filterResult = evaluateMessageFilters({
      account,
      fromAddress:
        (fetchedMessage?.from as { emailAddress?: { address?: string } } | undefined)?.emailAddress
          ?.address,
      subject: typeof fetchedMessage?.subject === "string" ? fetchedMessage.subject : "",
    });

    if (!filterResult.matched) {
      filteredOut.push({
        subscriptionId: notification.subscriptionId,
        messageId,
        reasons: filterResult.reasons,
      });
      getOutlook365Runtime().log("webhook.filtered", {
        plugin: "outlook365",
        account_id: subscription.accountId,
        subscription_id: notification.subscriptionId,
        reasons: filterResult.reasons,
      });
      continue;
    }

    normalizedEvents.push({
      source: "outlook365",
      tenantId: notification.tenantId || "unknown",
      accountId: subscription.accountId,
      eventId: createOpaqueId(12),
      eventType: notification.changeType || "updated",
      occurredAt: new Date().toISOString(),
      threadId: notification.resourceData?.id,
      subjectId: notification.resourceData?.id || subscription.resource,
      correlationId: notification.subscriptionId,
      payload: {
        resource: notification.resource,
        resourceData: notification.resourceData || {},
        message: fetchedMessage || {},
      },
    });
  }

  getOutlook365Runtime().log("webhook.received", {
    plugin: "outlook365",
    accepted_events: normalizedEvents.length,
  });

  return okJson({
    accepted: normalizedEvents.length,
    filtered: filteredOut.length,
    events: normalizedEvents,
    filteredOut,
  });
}

export async function handleLifecycleNotification(
  context: HttpRouteContext
): Promise<HttpRouteResult> {
  const payload = context.body ? parseJson<Record<string, unknown>>(context.body) : {};

  getOutlook365Runtime().log("subscription.lifecycle", {
    plugin: "outlook365",
    payload,
  });

  return okJson({
    accepted: true,
  });
}

export async function provisionMailboxSubscription(accountId: string): Promise<{
  accountId: string;
  subscriptionId: string;
}> {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, accountId);
  const accessToken = await getAccessToken(accountId);
  const client = new MicrosoftGraphClient(accessToken);
  const mailbox = resolvePrimaryMailbox(account);
  const publicBaseUrl = account.webhook?.publicBaseUrl;

  if (!publicBaseUrl) {
    throw new Error(`Account ${accountId} is missing webhook.publicBaseUrl`);
  }

  const clientState = resolveClientState(accountId);
  const notification = await client.createMailSubscription({
    resource: `/users/${mailbox}/mailFolders('Inbox')/messages`,
    notificationUrl: `${publicBaseUrl}/plugins/outlook365/webhook`,
    lifecycleNotificationUrl: `${publicBaseUrl}/plugins/outlook365/lifecycle`,
    clientState,
    expirationDateTime: new Date(
      Date.now() + SUBSCRIPTION_RENEWAL_WINDOW_MS + 45 * 60 * 1000
    ).toISOString(),
  });

  upsertSubscription({
    subscriptionId: notification.id,
    accountId,
    mailbox,
    resource: `/users/${mailbox}/mailFolders('Inbox')/messages`,
    expiresAt: notification.expirationDateTime,
    clientState,
  });

  getOutlook365Runtime().log("subscription.created", {
    plugin: "outlook365",
    account_id: accountId,
    subscription_id: notification.id,
  });

  return {
    accountId,
    subscriptionId: notification.id,
  };
}

export async function fetchMessageForNotification(input: {
  accountId: string;
  messageId: string;
}): Promise<Record<string, unknown>> {
  const config = getPluginConfig();
  const account = requireAccountConfig(config, input.accountId);
  const accessToken = await getAccessToken(input.accountId);
  const client = new MicrosoftGraphClient(accessToken);
  const mailbox = resolvePrimaryMailbox(account);
  const message = await client.getMessage(mailbox, input.messageId);

  return {
    id: message.id,
    conversationId: message.conversationId,
    internetMessageId: message.internetMessageId,
    subject: message.subject,
    receivedDateTime: message.receivedDateTime,
    from: message.from,
    bodyPreview: message.bodyPreview,
  };
}
