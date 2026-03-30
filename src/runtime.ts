import { createPluginRuntimeStore } from "openclaw/plugin-sdk/runtime-store";
import type { PluginRuntime } from "../runtime-api.js";

const { setRuntime: setOutlook365Runtime, getRuntime: getOutlook365Runtime } =
  createPluginRuntimeStore<PluginRuntime>("Outlook 365 runtime not initialized");

export { getOutlook365Runtime, setOutlook365Runtime };

