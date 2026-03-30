import { MICROSOFT_GRAPH_BASE_URL } from "./constants.js";
import { GraphMessage } from "./types.js";

export class MicrosoftGraphClient {
  constructor(private readonly accessToken: string) {}

  private async request<T>(path: string, init?: RequestInit): Promise<T> {
    const response = await fetch(`${MICROSOFT_GRAPH_BASE_URL}${path}`, {
      ...init,
      headers: {
        authorization: `Bearer ${this.accessToken}`,
        "content-type": "application/json",
        ...(init?.headers || {}),
      },
    });

    if (!response.ok) {
      throw new Error(`Microsoft Graph request failed with status ${response.status}`);
    }

    return (await response.json()) as T;
  }

  async getMessage(userIdOrMe: string, messageId: string): Promise<GraphMessage> {
    const subject = encodeURIComponent(userIdOrMe);
    const message = encodeURIComponent(messageId);
    return this.request<GraphMessage>(`/users/${subject}/messages/${message}`);
  }

  async createMailSubscription(input: {
    resource: string;
    notificationUrl: string;
    lifecycleNotificationUrl?: string;
    clientState: string;
    expirationDateTime: string;
  }): Promise<{ id: string; expirationDateTime: string }> {
    return this.request("/subscriptions", {
      method: "POST",
      body: JSON.stringify({
        changeType: "created,updated",
        notificationUrl: input.notificationUrl,
        lifecycleNotificationUrl: input.lifecycleNotificationUrl,
        resource: input.resource,
        clientState: input.clientState,
        expirationDateTime: input.expirationDateTime,
      }),
    });
  }

  async renewSubscription(
    subscriptionId: string,
    expirationDateTime: string
  ): Promise<{ id: string; expirationDateTime: string }> {
    return this.request(`/subscriptions/${encodeURIComponent(subscriptionId)}`, {
      method: "PATCH",
      body: JSON.stringify({
        expirationDateTime,
      }),
    });
  }
}

