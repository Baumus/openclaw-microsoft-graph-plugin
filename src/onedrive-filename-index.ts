import type { CatalogSnapshot } from "./onedrive-catalog.js";

type Item = CatalogSnapshot["items"][number];
type Filters = { directOnly?: boolean; fileExtension?: string; modifiedAfter?: string; modifiedBefore?: string };
const fold = (s: string) => s.normalize("NFC").toLocaleLowerCase("en-US");
export const stem = (s: string) => s.lastIndexOf(".") > 0 ? s.slice(0, s.lastIndexOf(".")) : s;
const tokens = (s: string): string[] => s.match(/\p{L}+|\p{Nd}+/gu) ?? [];
const accents = (s: string) => s.normalize("NFD").replace(/\p{M}/gu, "");
const transliterate = (s: string) => accents(s.replaceAll("ä", "ae").replaceAll("ö", "oe")
  .replaceAll("ü", "ue").replaceAll("ß", "ss").replaceAll("ø", "o").replaceAll("æ", "ae"));
export const digits = (s: string) => (s.match(/\p{Nd}+/gu) ?? []).join(":");

// At most one insertion, deletion, substitution or adjacent transposition.
function near(a: string, b: string) {
  const x = [...a], y = [...b];
  if (Math.min(x.length, y.length) < 4 || Math.abs(x.length - y.length) > 1) return false;
  let i = 0;
  while (i < x.length && x[i] === y[i]) i++;
  if (x.length !== y.length)
    return x.slice(i + Number(x.length > y.length)).join("") === y.slice(i + Number(y.length > x.length)).join("");
  return x.slice(i + 1).join("") === y.slice(i + 1).join("") ||
    (x[i] === y[i + 1] && x[i + 1] === y[i] && x.slice(i + 2).join("") === y.slice(i + 2).join(""));
}

function rank(name: string, q: string) {
  if (name === q) return 0;
  if (digits(q) && digits(name) !== digits(q)) return Infinity;
  if (stem(name) === q) return 1;
  if (name.includes(q)) return 2;
  let best = Infinity;
  for (const normalize of [accents, transliterate]) {
    const wanted = tokens(normalize(q));
    if (!wanted.length) continue;
    for (const value of [name, stem(name)]) {
      const actual = tokens(normalize(value));
      if (actual.join("") === wanted.join("")) return 3;
      if (actual.length !== wanted.length) continue;
      const a = actual.sort(), b = [...wanted].sort();
      if (a.join(" ") === b.join(" ")) best = Math.min(best, 4);
      // Cancel equal tokens as a multiset: an edit can change sort position.
      let left = 0, right = 0;
      const extra: string[] = [], missing: string[] = [];
      while (left < a.length && right < b.length && extra.length <= 1 && missing.length <= 1) {
        if (a[left] === b[right]) { left++; right++; }
        else if (a[left] < b[right]) extra.push(a[left++]);
        else missing.push(b[right++]);
      }
      if (extra.length + a.length - left === 1 && missing.length + b.length - right === 1 &&
          near(extra[0] ?? a[left], missing[0] ?? b[right])) best = Math.min(best, 5);
    }
  }
  return best;
}

// A folder can supply context, but never a hit on its own. Preserve
// complete numeric identifiers; allow one edit in a long filename token.
function contextual(name: string, alias: string, q: string) {
  const folder = alias.slice(0, Math.max(0, alias.lastIndexOf("/")));
  if (digits(q) && digits(name) !== digits(q) && digits(folder + "/" + name) !== digits(q)) return Infinity;
  const wanted = tokens(transliterate(q));
  const words = tokens(transliterate(name));
  const parents = tokens(transliterate(folder));
  let filename = false, edited = false, context = false;
  for (const word of wanted) {
    const matches = (part: string) => part === word ||
      (word.length >= 3 && !digits(word) && part.includes(word));
    if (words.some(matches)) filename = true;
    else if (parents.some(matches)) context = true;
    else if (!edited && !digits(word) && words.some(part => !digits(part) && near(part, word))) {
      edited = filename = true;
    } else return Infinity;
  }
  return filename ? 6 + Number(context) + 2 * Number(edited) : Infinity;
}

function post(map: Map<string, Item[]>, key: string, item: Item) {
  const list = map.get(key);
  if (list) list.push(item);
  else map.set(key, [item]);
}

export function filenameIndex(items: Item[]) {
  const names = new Map<string, Item[]>(), stems = new Map<string, Item[]>();
  const grams = new Map<string, Item[]>();
  const files = items.filter(item => item.kind === "file");
  for (const item of files) {
    const name = fold(item.name);
    post(names, name, item);
    post(stems, stem(name), item);
    const seen = new Set<string>();
    for (let i = 0; i < name.length; i++) {
      const gram = name.slice(i, i + 3);
      if (!seen.has(gram)) post(grams, gram, item);
      seen.add(gram);
    }
  }
  return (mode: string, query: string, path: string, filters: Filters, variants: string[] = []) => {
    const q = fold(query), prefix = path ? path + "/" : "";
    const ranked = mode === "filename_ranked";
    const terms = [...new Set([q, ...variants.map(fold)])];
    const candidates = mode === "filename_exact" ? names.get(q) : mode === "filename_stem" ? stems.get(stem(q))
      : mode === "filename_contains" && q.length >= 3 ? grams.get(q.slice(0, 3)) : files;
    const hits = new Map<string, { item: Item; path: string; score: number; key: string }>();
    for (const item of candidates ?? []) {
      const name = fold(item.name);
      if ((filters.fileExtension && !name.endsWith("." + filters.fileExtension)) ||
          (filters.modifiedAfter && item.modifiedAt < Date.parse(filters.modifiedAfter)) ||
          (filters.modifiedBefore && item.modifiedAt >= Date.parse(filters.modifiedBefore)) ||
          (mode === "filename_contains" && !name.includes(q))) continue;
      const key = JSON.stringify([item.identity.drive, item.identity.item]);
      const scores = ranked ? terms.map(term => term.includes("/") ? Infinity : rank(name, term)) : [];
      for (const alias of item.aliases) {
        if (!alias.startsWith(prefix) || (filters.directOnly && alias.slice(prefix.length).includes("/"))) continue;
        const prior = hits.get(key);
        // Compare data only. Never resolve a path derived from the query.
        const score = ranked ? Math.min(...terms.map((term, i) => {
          if (term.includes("/")) return fold(alias) === term.replace(/^\//, "") ? -1 : Infinity;
          return Number.isFinite(scores[i]) ? scores[i] : contextual(name, fold(alias), term);
        })) : name === q ? 0 : 1;
        if (prior && (prior.score < score || (prior.score === score && alias >= prior.path))) continue;
        if (Number.isFinite(score)) hits.set(key, { item, path: alias, score, key });
      }
    }
    const compare = (a: string, b: string) => a < b ? -1 : a > b ? 1 : 0;
    return [...hits.values()].sort((a, b) => a.score - b.score || compare(a.path, b.path) || compare(a.key, b.key));
  };
}
