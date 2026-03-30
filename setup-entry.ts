import { defineSetupPluginEntry } from "openclaw/plugin-sdk/core";
import { outlook365SetupAdapter } from "./src/setup.js";

export default defineSetupPluginEntry({
  id: "outlook365",
  name: "Outlook 365",
  description: "Setup surface for Outlook 365 Microsoft Graph onboarding.",
  setup: outlook365SetupAdapter,
});

