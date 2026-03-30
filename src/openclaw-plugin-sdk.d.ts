declare module "openclaw/plugin-sdk/core" {
  export interface DefineChannelPluginEntryInput {
    id: string;
    name: string;
    description: string;
    plugin: unknown;
    setRuntime?: (runtime: any) => void;
  }

  export function defineChannelPluginEntry(
    input: DefineChannelPluginEntryInput
  ): DefineChannelPluginEntryInput;
}

declare module "openclaw/plugin-sdk/runtime-store" {
  export function createPluginRuntimeStore<T>(message: string): {
    setRuntime: (runtime: T) => void;
    getRuntime: () => T;
  };
}
