# openclaw-outlook365

OpenClaw Outlook 365 channel plugin scaffold for Microsoft Graph-based mail triggers.

## What This Repository Is

This repository is a public-ready starting point for an OpenClaw plugin that:

- authenticates against Microsoft 365 using Microsoft identity platform OAuth
- receives Outlook 365 / Microsoft Graph mail notifications
- normalizes inbound mail events
- maps Outlook threads to OpenClaw sessions
- keeps business logic outside the plugin

## What This Repository Is Not

This plugin is intentionally an **integration boundary**, not the SAP workflow engine.

It should own:

- OAuth onboarding
- Graph webhook receipt
- subscription lifecycle management
- mailbox event normalization
- thread correlation
- optional outbound replies

It should not own:

- SAP authorization rules
- ServiceNow ticket policy
- customer-specific orchestration logic
- role assignment workflows

## Recommended Architecture

```text
Outlook 365
  -> Microsoft Graph change notification
  -> openclaw-outlook365 plugin
  -> normalized event
  -> auth-automation-orchestrator
  -> OpenClaw execution nodes
```

## Repository Layout

```text
.
├── docs/
│   └── architecture.md
├── src/
│   ├── config-schema.ts
│   ├── openclaw-plugin-sdk.d.ts
│   ├── plugin.ts
│   ├── runtime.ts
│   └── types.ts
├── index.ts
├── openclaw.plugin.json
├── package.json
├── runtime-api.ts
└── tsconfig.json
```

## Planned Features

- delegated OAuth onboarding with PKCE
- optional application-permission mode for shared mailboxes
- Graph subscription creation and renewal
- webhook validation and lifecycle notifications
- message fetch and normalization
- outbound reply adapter
- health and status surfaces

## Local Validation

```bash
npm install
npm run check
```

## Public Plugin Design Rules

- keep vendor integration logic inside the plugin
- keep business workflows outside the plugin
- use SecretRef-style config for secrets
- treat webhook handlers as fast-ack ingress points
- make all external event handling replay-safe

## References

- [Architecture](./docs/architecture.md)
- [Development Guidelines](./docs/development-guidelines.md)

