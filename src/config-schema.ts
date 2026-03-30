export const outlook365ConfigSchema = {
  type: "object",
  additionalProperties: false,
  properties: {
    accounts: {
      type: "object",
      additionalProperties: {
        type: "object",
        additionalProperties: false,
        properties: {
          enabled: { type: "boolean" },
          tenantId: { type: "string", minLength: 1 },
          clientId: { type: "string", minLength: 1 },
          authMode: {
            type: "string",
            enum: ["oauth-delegated", "application"],
          },
          clientSecretRef: { type: ["object", "string"] },
          refreshTokenRef: { type: ["object", "string"] },
          mailboxes: {
            type: "array",
            items: { type: "string", minLength: 1 },
          },
          folders: {
            type: "array",
            items: { type: "string", minLength: 1 },
          },
          scopes: {
            type: "array",
            items: { type: "string", minLength: 1 },
          },
        },
        required: ["tenantId", "clientId", "authMode"],
      },
    },
  },
} as const;

