export const MAX_EXPORT_CHANGE_KEY_LENGTH = 1024;

// Graph keys are opaque: reject blank input, but never normalize a valid key.
export function assertExportChangeKey(key: unknown): asserts key is string {
  if (typeof key !== "string" || !key.trim() || key.length > MAX_EXPORT_CHANGE_KEY_LENGTH)
    throw new Error("invalid_change_key");
}
