import { listAccountIds } from "./config.js";
import { setPluginConfig } from "./state.js";
import { Outlook365PluginConfig, SetupAdapter } from "./types.js";

export const outlook365SetupAdapter: SetupAdapter = {
  inspect(config: Outlook365PluginConfig) {
    setPluginConfig(config);
    const accountIds = listAccountIds(config);

    return {
      configuredAccounts: accountIds,
      missingAccounts: accountIds.length === 0 ? ["default"] : [],
    };
  },
  getNextSteps() {
    return [
      "Configure at least one Outlook 365 account in openclaw.plugin.json or host config.",
      "Call GET /plugins/outlook365/oauth/start?accountId=<id>&redirectUri=<uri> to begin Microsoft OAuth.",
      "Set webhook.publicBaseUrl and provision Graph subscriptions after OAuth completes.",
    ];
  },
};

