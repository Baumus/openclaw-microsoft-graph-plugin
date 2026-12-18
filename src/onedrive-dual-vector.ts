import { endianness } from "node:os";

const littleEndian = endianness() === "LE";
// One row per document, little endian, no per-row norm.
const dimensions = 768;
export function packDual(title: ArrayLike<number>, context: ArrayLike<number>) {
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

export function scoreDual(bytes: Buffer, query: ArrayLike<number>) {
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

// Snapshot validated components once per invocation, never across queries.
function checkedComponents(input: ArrayLike<number>) {
  if (input.length !== dimensions) throw Error("semantic_unavailable");
  const values = new Float64Array(dimensions);
  for (let i = 0; i < dimensions; i++) {
    const value = input[i];
    if (!Number.isFinite(value) || Math.abs(value) > 1) throw Error("semantic_unavailable");
    values[i] = value;
  }
  return values;
}

function scoreDualChecked(bytes: Buffer | Int16Array, values: Float64Array) {
  let sum = 0;
  if (bytes instanceof Int16Array) {
    for (let i = 0; i < dimensions; i++) {
      const component = bytes[i];
      if (component === -32768) throw Error("semantic_unavailable");
      sum += component * values[i];
    }
    return sum / 32767;
  }
  for (let i = 0; i < dimensions; i++) {
    const component = bytes.readInt16LE(i * 2);
    if (component === -32768) throw Error("semantic_unavailable");
    sum += component * values[i];
  }
  return sum / 32767;
}

// Rank the complete eligible projection. A top-K prefilter would let an
// unrelated item change which surviving records receive contextual scores.
export function rankDual<T extends {score: number}>(hits: readonly T[],
  vectors: ReadonlyMap<number, Int8Array>, query: ArrayLike<number>,
  adjust: (hit:T, value:number) => number = (_, value) => value >= .10 ? value : -Infinity,
  neutral?: ArrayLike<number>) {
  if (vectors.size !== hits.length || query.length !== dimensions)
    throw Error("semantic_unavailable");
  const components = checkedComponents(query);
  const baseline = neutral === undefined ? undefined : checkedComponents(neutral);
  let norm = 0;
  for (let k = 0; k < dimensions; k++) norm += components[k] ** 2;
  if (!Number.isFinite(norm) || Math.abs(norm - 1) > .001)
    throw Error("semantic_unavailable");
  return hits.map((hit, i) => {
    const row = vectors.get(i);
    if (!(row instanceof Int8Array) || row.byteLength !== dimensions * 2)
      throw Error("semantic_unavailable");
    // Native views require aligned little-endian storage. Keep the wire format portable.
    const bytes = littleEndian && row.byteOffset % 2 === 0
      ? new Int16Array(row.buffer, row.byteOffset, dimensions)
      : Buffer.from(row.buffer, row.byteOffset, row.byteLength);
    const value = scoreDualChecked(bytes, components);
    // Subtract the empty E5 prompt only for ordering, never for admission.
    const admitted = Number.isFinite(hit.score) ? value : adjust(hit, value);
    const bias = baseline && Number.isFinite(admitted) ? scoreDualChecked(bytes, baseline) : 0;
    return {hit, value: admitted - bias, priority: Math.min(hit.score, 2)};
  }).filter(({hit,value}) => Number.isFinite(value)).sort((a,b) => a.priority - b.priority || b.value - a.value).map(x => x.hit);
}
