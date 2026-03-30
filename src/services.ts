import { SUBSCRIPTION_RENEWAL_WINDOW_MS } from "./constants.js";
import { MicrosoftGraphClient } from "./graph-client.js";
import { getOutlook365Runtime } from "./runtime.js";
import { listSubscriptions, upsertSubscription } from "./state.js";
import { ServiceContext } from "./types.js";
import { getAccessToken } from "./token-manager.js";

export async function renewSubscriptions(_context: ServiceContext): Promise<void> {
  const subscriptions = listSubscriptions();

  for (const subscription of subscriptions) {
    const renewAt = new Date(subscription.expiresAt).getTime() - SUBSCRIPTION_RENEWAL_WINDOW_MS;
    if (renewAt > Date.now()) {
      continue;
    }

    const accessToken = await getAccessToken(subscription.accountId);
    const client = new MicrosoftGraphClient(accessToken);
    const renewed = await client.renewSubscription(
      subscription.subscriptionId,
      new Date(Date.now() + 60 * 60 * 1000).toISOString()
    );

    upsertSubscription({
      ...subscription,
      expiresAt: renewed.expirationDateTime,
    });

    getOutlook365Runtime().log("subscription.renewed", {
      plugin: "outlook365",
      account_id: subscription.accountId,
      subscription_id: subscription.subscriptionId,
    });
  }
}

export async function reconcileMailboxState(_context: ServiceContext): Promise<void> {
  getOutlook365Runtime().log("subscription.reconciliation", {
    plugin: "outlook365",
    status: "noop_scaffold",
  });
}

