/**
 * Shared for the same reason as the approval snapshot store: the host may import this bundle more
 * than once per process, so a module-scoped resolver can be set in one instance and read as
 * undefined in another.
 */
const PLUGIN_STATE_DIR_RESOLVER_KEY = Symbol.for("@baumus/openclaw-microsoft-graph/plugin-state-dir-resolver");
export function getResolvePluginStateDir(): (() => string) | undefined {
  return (globalThis as Record<symbol, unknown>)[PLUGIN_STATE_DIR_RESOLVER_KEY] as (() => string) | undefined;
}
export function setResolvePluginStateDir(resolver: () => string): void {
  (globalThis as Record<symbol, unknown>)[PLUGIN_STATE_DIR_RESOLVER_KEY] = resolver;
}
