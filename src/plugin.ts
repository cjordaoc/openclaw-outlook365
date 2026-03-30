import { outlook365ConfigSchema } from "./config-schema.js";
import {
  handleGraphWebhook,
  handleLifecycleNotification,
  handleOAuthCallback,
  handleOAuthStart,
} from "./routes.js";
import { reconcileMailboxState, renewSubscriptions } from "./services.js";
import type { PluginRegistrationApi, PluginRegistrationHooks } from "./types.js";

export interface Outlook365ChannelPlugin {
  kind: "channel";
  meta: {
    id: string;
    label: string;
    selectionLabel: string;
    docsPath: string;
    blurb: string;
    aliases: string[];
  };
  configSchema: typeof outlook365ConfigSchema;
  register(api: PluginRegistrationApi): void;
  hooks: PluginRegistrationHooks;
}

function registerWebhookRoutes(api: PluginRegistrationApi): void {
  api.registerHttpRoute({
    method: "GET",
    path: "/plugins/outlook365/oauth/start",
    description: "Start Microsoft OAuth onboarding for an Outlook 365 account.",
    handlerName: "handleOAuthStart",
  });

  api.registerHttpRoute({
    method: "GET",
    path: "/plugins/outlook365/oauth/callback",
    description: "Receive Microsoft OAuth callback and persist delegated credentials.",
    handlerName: "handleOAuthCallback",
  });

  api.registerHttpRoute({
    method: "POST",
    path: "/plugins/outlook365/webhook",
    description: "Receive Microsoft Graph change notifications for mail resources.",
    handlerName: "handleGraphWebhook",
  });

  api.registerHttpRoute({
    method: "POST",
    path: "/plugins/outlook365/lifecycle",
    description: "Receive Microsoft Graph lifecycle notifications for subscription health.",
    handlerName: "handleLifecycleNotification",
  });
}

function registerBackgroundServices(api: PluginRegistrationApi): void {
  api.registerService({
    id: "outlook365.subscription-renewal",
    description: "Renew expiring Microsoft Graph subscriptions before they lapse.",
    schedule: "*/10 * * * *",
    handlerName: "renewSubscriptions",
  });

  api.registerService({
    id: "outlook365.reconciliation",
    description: "Replay missed notifications and reconcile mailbox subscription state.",
    schedule: "*/30 * * * *",
    handlerName: "reconcileMailboxState",
  });
}

export const outlook365Plugin: Outlook365ChannelPlugin = {
  kind: "channel",
  meta: {
    id: "outlook365",
    label: "Outlook 365",
    selectionLabel: "Outlook 365 (Mail)",
    docsPath: "/channels/outlook365",
    blurb: "Outlook 365 email channel integration via Microsoft Graph",
    aliases: ["microsoft-365-mail", "o365-mail", "graph-mail"],
  },
  configSchema: outlook365ConfigSchema,
  hooks: {
    handlers: {
      handleOAuthStart,
      handleOAuthCallback,
      handleGraphWebhook,
      handleLifecycleNotification,
    },
    services: {
      renewSubscriptions,
      reconcileMailboxState,
    },
  },
  register(api: PluginRegistrationApi): void {
    api.log("Registering Outlook 365 plugin scaffold", {
      plugin: "outlook365",
      boundary: "integration-only",
    });

    registerWebhookRoutes(api);
    registerBackgroundServices(api);
  },
};
