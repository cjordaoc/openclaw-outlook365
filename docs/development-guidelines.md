# Development Guidelines

## Plugin Boundary

This plugin is an integration adapter.

Keep inside the plugin:

- Microsoft OAuth
- Graph API access
- mailbox subscriptions
- webhook verification
- thread correlation
- event normalization
- optional outbound mail replies

Keep outside the plugin:

- SAP authorization policy
- customer-specific orchestration
- ServiceNow workflow logic
- ticket approval decision trees

## Shared Rules

- use strict config schemas
- use SecretRef-style secret storage
- keep webhook handlers fast-ack
- make event processing replay-safe and idempotent
- keep structured logging consistent
- separate vendor API clients from route handlers

## Authentication

Primary mode:

- Microsoft identity platform OAuth 2.0 authorization code flow with PKCE

Optional enterprise mode:

- application permissions for shared/service mailboxes

## Operational Standard

Every production-ready revision should expose:

- account/config health
- token health
- subscription health
- last successful webhook receipt
- replay/reconciliation capability

