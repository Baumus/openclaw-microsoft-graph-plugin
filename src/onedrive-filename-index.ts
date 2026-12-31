import type { CatalogSnapshot } from "./onedrive-catalog.js";

type Item = CatalogSnapshot["items"][number];
export type DiscoveryOptions = { fileExtensions?: string[]; sortBy?: "modified_desc" | "relevance"; includeRecentUnmatched?: boolean; pageSize?: number };
type Filters = DiscoveryOptions & { directOnly?: boolean; fileExtension?: string; modifiedAfter?: string; modifiedBefore?: string };
const fold = (s: string) => s.normalize("NFC").toLocaleLowerCase("en-US");
export const stem = (s: string) => s.lastIndexOf(".") > 0 ? s.slice(0, s.lastIndexOf(".")) : s;
const tokens = (s: string): string[] => s.match(/\p{L}+|\p{Nd}+/gu) ?? [];
const accents = (s: string) => s.normalize("NFD").replace(/\p{M}/gu, "");
const transliterate = (s: string) => accents(s.replaceAll("ä", "ae").replaceAll("ö", "oe")
  .replaceAll("ü", "ue").replaceAll("ß", "ss").replaceAll("ø", "o").replaceAll("æ", "ae"));
export const digits = (s: string) => (s.match(/\p{Nd}+/gu) ?? []).join(":");

// At most one insertion, deletion, substitution or adjacent transposition.
function near(a: string, b: string) {
  if (Math.abs(a.length - b.length) > 2) return false;
  const x = [...a], y = [...b];
  if (Math.min(x.length, y.length) < 4 || Math.abs(x.length - y.length) > 1) return false;
  let i = 0;
  while (i < x.length && x[i] === y[i]) i++;
  if (x.length !== y.length)
    return x.slice(i + Number(x.length > y.length)).join("") === y.slice(i + Number(y.length > x.length)).join("");
  return x.slice(i + 1).join("") === y.slice(i + 1).join("") ||
    (x[i] === y[i + 1] && x[i + 1] === y[i] && x.slice(i + 2).join("") === y.slice(i + 2).join(""));
}

function form(value: string, query: boolean) {
  const words = tokens(value), stemWords = tokens(stem(value));
  return { words: query ? [...new Set(words)] : words, joined: words.join(""),
    stemWords, stem: stemWords.join("") };
}

function prepare(value: string, query = false) {
  const plain = accents(value), alternate = transliterate(value);
  const primary = form(plain, query);
  return { value, numbers: digits(value), primary, alternate: plain === alternate ? primary : form(alternate, query) };
}
type Parts = ReturnType<typeof prepare>;

function matches(words: string[], term: string, numbered: boolean) {
  for (const word of words) {
    if (word === term || (term.length >= (numbered ? 4 : 3) && word.includes(term) && !/^\p{Nd}/u.test(term))) return true;
  }
  return false;
}

// German linking elements: require substantial whole words on both sides.
const link = /^(?:s|es|n|en|er|e)$/;

// Join only adjacent stem tokens, never folder boundaries or the file extension.
function compound(words: string[], term: string) {
  if (term.length < 6) return false;
  for (let i = 1; i < words.length; i++) {
    const left = words[i - 1], right = words[i];
    const gap = term.length - left.length - right.length;
    if (gap < 0 || gap > 2 || left.length < 3 || right.length < 3 ||
        !term.startsWith(left) || !term.endsWith(right)) continue;
    if (!gap || (left.length >= 4 && right.length >= 4 && link.test(term.slice(left.length, -right.length))))
      return true;
  }
  return false;
}

// For partial matches, prefer filename evidence over directory-only hits,
// then the fraction of distinct query terms covered within each tier.
function contextual(name: Parts["primary"], folder: Parts["primary"], query: Parts["primary"], numbered: boolean) {
  const { words } = name, wanted = query.words;
  if (!wanted.length) return Infinity;
  if (name.joined === query.joined || name.stem === query.joined) return 3;
  let filename = 0, context = 0, missing = 0, unmatched = "";
  for (const term of wanted) {
    if (matches(words, term, numbered) || compound(name.stemWords, term)) filename++;
    else if (matches(folder.words, term, numbered)) context++;
    else {
      if (term.length < 4 || /^\p{Nd}/u.test(term)) return Infinity;
      missing++;
      unmatched = term;
    }
  }
  if (!missing) {
    if (!context) return 5;
    if (!filename) return 7;
    // Within mixed matches prefer stems explained entirely by literal query words.
    // Keep siblings with extra qualifiers and preserve path order for equal evidence.
    return name.stemWords.length === filename && name.stemWords.every(word => wanted.includes(word)) &&
      new Set(name.stemWords).size === filename ? 5.5 : 6;
  }
  if (missing === 1) {
    // One noun ending beyond the edit budget, never on a folder or extension.
    if (unmatched.length >= 7 && name.stemWords.some(word => word.length >= 5 &&
        unmatched.startsWith(word) && /^(?:en|er|es|ern)$/.test(unmatched.slice(word.length)))) return 9.5;
    if (words.some(word => !/^\p{Nd}/u.test(word) && near(word, unmatched))) return 10;
  }
  const evidence = filename + context;
  return evidence >= 2 ? 8 + Number(!filename) + missing / wanted.length : Infinity;
}

function rank(name: Parts, folder: Parts, query: Parts) {
  const q = query.value;
  if (name.value === q) return 0;
  if (query.numbers && query.numbers !== name.numbers &&
      query.numbers !== (folder.numbers && name.numbers ? folder.numbers + ":" + name.numbers :
        folder.numbers || name.numbers)) return Infinity;
  if (stem(name.value) === q) return 1;
  if (!query.numbers && name.value.includes(q) && (q.length >= 4 || !query.primary.words.length)) return 2;
  const score = contextual(name.primary, folder.primary, query.primary, !!query.numbers);
  if (name.primary === name.alternate && folder.primary === folder.alternate && query.primary === query.alternate)
    return score;
  return Math.min(score, contextual(name.alternate, folder.alternate, query.alternate, !!query.numbers));
}

function post(map: Map<string, Item[]>, key: string, item: Item) {
  const list = map.get(key);
  if (list) list.push(item);
  else map.set(key, [item]);
}

// Try only observed query lengths, not a Cartesian product of variant terms.
function fusedScore(words: string[], pool: Set<string>, lengths: Set<number>) {
  let score = Infinity;
  for (const word of words) {
    if (word.length < 8) continue;
    for (const size of lengths) {
      if (size > word.length - 4) continue;
      const left = word.slice(0, size);
      if (!pool.has(left)) continue;
      for (let gap = 0; gap <= 2; gap++) {
        const right = word.slice(size + gap);
        if (right === left || !pool.has(right)) continue;
        if (!gap) return 11.5;
        if (link.test(word.slice(size, size + gap))) score = 12.5;
      }
    }
  }
  return score;
}

// Score one projected route without building a second index.
export function routeRanker(query: string) {
  const term = prepare(fold(query));
  return (path: string) => {
    if (term.value.includes("/")) return fold(path) === term.value.replace(/^\//, "") ? -1 : Infinity;
    const split = path.lastIndexOf("/");
    return rank(prepare(fold(path.slice(split + 1))), prepare(fold(path.slice(0, Math.max(0, split)))), term);
  };
}

export function filenameIndex(items: Item[]) {
  const names = new Map<string, Item[]>(), stems = new Map<string, Item[]>();
  const grams = new Map<string, Item[]>();
  // Count each substantial stem token once per file, never per alias or extension.
  const frequency = new Map<string, number>();
  const metadata = new Map<string, Parts>();
  function parts(value: string) {
    let entry = metadata.get(value);
    if (!entry) {
      entry = prepare(fold(value));
      metadata.set(value, entry);
    }
    return entry;
  }
  const files = items.filter(item => item.kind === "file");
  for (const item of files) {
    const file = parts(item.name), name = file.value;
    for (const word of new Set(file.primary.stemWords)) {
      if (word.length >= 7) frequency.set(word, (frequency.get(word) ?? 0) + 1);
    }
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
    // A translated or abbreviated variant must not drop or change primary digit runs.
    const requiredDigits = ranked ? digits(q) : "";
    const terms = ranked ? [...new Set([q, ...variants.map(fold)])]
      .filter(term => !requiredDigits || digits(term) === requiredDigits)
      .map(term => prepare(term, true)) : [];
    // Last resort: combine distinct literal stem words from different formulations.
    // Never reinterpret paths, numeric constraints or short identifiers as optional.
    const pooled = terms.length > 1 && terms.every(t => !t.numbers && !t.value.includes("/") &&
      t.primary.words.every(w => w.length >= 4))
      ? new Set(terms.flatMap(t => t.primary.words)) : undefined;
    const lengths = pooled && new Set([...pooled].map(word => word.length));
    // Only repeated, whole query anchors may stand alone. Cap the fan-out
    // even in large catalogs; skip the fallback for broad variant lists.
    const anchors = new Set<string>();
    if (pooled && pooled.size <= 32) {
      const seen = new Set<string>();
      const limit = Math.min(4, Math.ceil(files.length / 100));
      for (const term of terms) {
        if (term.primary.words.length < 2) continue;
        for (const word of term.primary.words) {
          if (seen.has(word) && (frequency.get(word) ?? Infinity) <= limit) anchors.add(word);
          seen.add(word);
        }
      }
    }
    const candidates = mode === "filename_exact" ? names.get(q) : mode === "filename_stem" ? stems.get(stem(q))
      : mode === "filename_contains" && q.length >= 3 ? grams.get(q.slice(0, 3)) : files;
    const hits = new Map<string, { item: Item; path: string; score: number; key: string }>();
    for (const item of candidates ?? []) {
      const file = parts(item.name), name = file.value;
      if ((filters.fileExtensions && !filters.fileExtensions.some(ext => name.endsWith("." + ext))) ||
          (filters.fileExtension && !name.endsWith("." + filters.fileExtension)) ||
          (filters.modifiedAfter && item.modifiedAt < Date.parse(filters.modifiedAfter)) ||
          (filters.modifiedBefore && item.modifiedAt >= Date.parse(filters.modifiedBefore)) ||
          (mode === "filename_contains" && !name.includes(q))) continue;
      for (const alias of item.aliases) {
        if (!alias.startsWith(prefix) || (filters.directOnly && alias.slice(prefix.length).includes("/"))) continue;
        let score = name === q ? 0 : 1;
        if (ranked) {
          score = Infinity;
          const folder = parts(alias.slice(0, Math.max(0, alias.lastIndexOf("/"))));
          for (const term of terms) {
            // Compare data only. Never resolve a path derived from the query.
            const candidate = term.value.includes("/")
              ? fold(alias) === term.value.replace(/^\//, "") ? -1 : Infinity
              : rank(file, folder, term);
            score = Math.min(score, candidate);
          }
          if (!Number.isFinite(score) && pooled && !file.numbers) {
            // A whole single-word stem and a different direct parent are stronger
            // than arbitrary folder tokens. Never pool evidence across aliases.
            const anchor = file.primary.stemWords[0];
            if (file.primary.stemWords.length === 1 && pooled.has(anchor) && !folder.numbers &&
                accents(stem(file.value)) === anchor) {
              const parent = accents(folder.value.slice(folder.value.lastIndexOf("/") + 1));
              if (parent !== anchor && pooled.has(parent)) score = 13;
            }
            // A complete split compound can also be supported by a distinct
            // direct parent. Do not treat either half as independent support.
            const stemWords = file.primary.stemWords;
            if (stemWords.length === 2 && !folder.numbers && pooled.size <= 32) {
              const parent = accents(folder.value.slice(folder.value.lastIndexOf("/") + 1));
              if (pooled.has(parent) && !stemWords.includes(parent)) {
                for (const term of pooled) {
                  if (term !== parent && compound(stemWords, term)) {
                    score = 13.5;
                    break;
                  }
                }
              }
            }
            let first: string | undefined;
            for (const word of file.primary.stemWords) {
              if (!pooled.has(word)) continue;
              if (first && word !== first) {
                score = 11;
                break;
              }
              first = word;
            }
            // A joined pair must not reuse the literal anchor as one of its halves.
            if (first && !Number.isFinite(score)) {
              const words = file.primary.stemWords;
              for (let i = 1; i < words.length; i++) {
                const left = words[i - 1], right = words[i];
                if (left === first || right === first || left.length < 3 || right.length < 3) continue;
                if (pooled.has(left + right) || (pooled.size <= 32 && [...pooled].some(term =>
                    term !== first && compound([left, right], term)))) {
                  score = 12;
                  break;
                }
              }
            }
          }
          if (!Number.isFinite(score) && pooled && lengths && !file.numbers)
            score = fusedScore(file.primary.stemWords, pooled, lengths);
          if (anchors.size && !file.numbers && !folder.numbers && score >= 7) {
            const words = file.primary.stemWords;
            if (words.some(word => anchors.has(word))) {
              // Promote corroborated filename hits above directory-only noise.
              // A lone anchor needs a concise, non-repeating stem.
              if (Number.isFinite(score) && score !== 7) score = 6.5 + score / 100;
              else if (words.length <= 3 && new Set(words).size === words.length)
                score = Math.min(score, 14);
            }
          }
          if (!Number.isFinite(score) && !(filters.includeRecentUnmatched && Number.isFinite(item.modifiedAt))) continue;
        }
        const key = JSON.stringify([item.identity.drive, item.identity.item]);
        const prior = hits.get(key);
        if (prior && (prior.score < score || (prior.score === score && alias >= prior.path))) continue;
        hits.set(key, { item, path: alias, score, key });
      }
    }
    const compare = (a: string, b: string) => a < b ? -1 : a > b ? 1 : 0;
    const ordered = [...hits.values()].sort((a, b) => {
      if (filters.sortBy === "modified_desc") {
        const time = (ms: number) => Number.isFinite(ms) ? ms : -Infinity;
        const delta = time(b.item.modifiedAt) - time(a.item.modifiedAt);
        if (delta) return delta;
      }
      return a.score - b.score || compare(a.path, b.path) || compare(a.key, b.key);
    });
    if (!filters.includeRecentUnmatched) return ordered;
    // Partition only after scoped identity deduplication. Never truncate the
    // tail: an opaque offset must be able to resume the same stable sequence.
    const matches = ordered.filter(h => Number.isFinite(h.score));
    const recent = ordered.filter(h => !Number.isFinite(h.score));
    const size = Math.max(2, filters.pageSize ?? 5);
    const out: typeof ordered = [];
    for (let m = 0, r = 0; m < matches.length || r < recent.length;) {
      const n = Math.min(matches.length - m, Math.max(Math.ceil(size / 2), size - (recent.length - r)));
      out.push(...matches.slice(m, m + n), ...recent.slice(r, r + size - n));
      m += n;
      r += size - n;
    }
    return out;
  };
}

export function discoveryEvidence(score: number, source: "catalog" | "live", filters: DiscoveryOptions) {
  const match_type = score <= 0 ? "exact" : "lexical";
  if (!filters.sortBy) return { match_type };
  const shared = { match_source: source, requires_content_verification: true };
  return Number.isFinite(score)
    ? { ...shared, match_type, match_reasons: [score <= 0 ? "exact" : "filename_or_path"], rank_cost: score }
    : { ...shared, match_type: "recent_unmatched", match_reasons: ["modified_time_only"] };
}
