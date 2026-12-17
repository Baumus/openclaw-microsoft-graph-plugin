// Development only. One row per document, little endian, no per-row norm.
const dimensions = 768;
export function packDual(title, context) {
  if (title.length !== dimensions || context.length !== dimensions)
    throw new RangeError("Invalid dual vector width");
  const bytes = Buffer.alloc(dimensions * 2);
  for (let i = 0; i < dimensions; i++) {
    const a = title[i], b = context[i];
    if (!Number.isFinite(a) || !Number.isFinite(b) || Math.abs(a) > 1 || Math.abs(b) > 1)
      throw new RangeError("Invalid dual vector component");
    bytes.writeInt16LE(Math.round((a + b) * .5 * 32767), i * 2);
  }
  return bytes;
}

export function scoreDual(bytes, query) {
  if (!Buffer.isBuffer(bytes) || bytes.length !== dimensions * 2 || query.length !== dimensions)
    throw new RangeError("Invalid dual vector width");
  let sum = 0;
  for (let i = 0; i < dimensions; i++) {
    const value = bytes.readInt16LE(i * 2);
    if (value === -32768 || !Number.isFinite(query[i]) || Math.abs(query[i]) > 1)
      throw new RangeError("Invalid dual vector component");
    sum += value * query[i];
  }
  return sum / 32767;
}
