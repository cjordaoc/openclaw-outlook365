import { defineChannelPluginEntry } from "openclaw/plugin-sdk/core";
import { outlook365Plugin } from "./src/plugin.js";
import { setOutlook365Runtime } from "./src/runtime.js";

export default defineChannelPluginEntry({
  id: "outlook365",
  name: "Outlook 365",
  description: "Outlook 365 mail channel plugin for OpenClaw using Microsoft Graph.",
  plugin: outlook365Plugin,
  setRuntime: setOutlook365Runtime,
});

