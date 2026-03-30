# Outlook 365 Plugin Architecture

## Scope

`openclaw-outlook365` is responsible for Outlook 365 connectivity only.

It should:

- connect to Microsoft Graph
- manage OAuth and tokens
- manage Graph subscriptions
- receive and validate webhook notifications
- filter messages by sender/domain/subject convention
- normalize messages into a stable event contract
- route normalized events into OpenClaw session boundaries

It should not:

- decide SAP authorization outcomes
- perform customer-specific workflow branching
- contain ServiceNow-specific business policy

## Authentication

Primary authentication mode:

- Microsoft identity platform OAuth 2.0 authorization code flow with PKCE

Optional enterprise mode:

- application permissions for shared mailbox or service mailbox processing

The plugin should store:

- tenant id
- client id
- scopes
- refresh token or client secret via SecretRef
- subscription metadata

## Core Routes

- `GET /plugins/outlook365/oauth/start`
- `GET /plugins/outlook365/oauth/callback`
- `POST /plugins/outlook365/webhook`
- `POST /plugins/outlook365/lifecycle`

Implemented in this repository as:

- OAuth URL generation and PKCE verifier storage
- authorization code exchange
- Graph validation token response
- notification normalization
- lifecycle acknowledgement

## Core Services

- subscription renewal
- lifecycle reconciliation
- replay / reconciliation for missed notifications

Implemented in this repository as:

- subscription renewal scaffold
- reconciliation placeholder
- in-memory token/subscription state for local development

## Event Contract

The plugin should normalize external mail events into a shape like:

```ts
type NormalizedMailEvent = {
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
};
```

## Processing Boundary

The plugin is an adapter.

The orchestrator is the decision-maker.

Flow:

1. Microsoft Graph emits a change notification.
2. The plugin verifies and accepts the webhook.
3. The plugin fetches message details and evaluates configured filters.
4. The plugin normalizes only matching messages.
5. The plugin forwards matching events to the control plane.
6. The control plane decides what workflow to run.
