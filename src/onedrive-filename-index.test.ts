import { describe, expect, it } from "vitest";
import { filenameIndex } from "./onedrive-filename-index.js";

type Item = Parameters<typeof filenameIndex>[0][number];
const start = "2026-03-01T00:00:00Z";
const end = "2026-03-02T00:00:00Z";
function file(item: string, name: string, dirs = [""], drive = "home", modifiedAt = Date.parse(start)): Item {
  return { identity: { drive, item }, name, kind: "file", parent: { drive, item: "parent" },
    version: "v1", modifiedAt, aliases: dirs.map(dir => dir ? dir + "/" + name : name) };
}

function search(rows: Item[]) {
  const find = filenameIndex(rows);
  return (mode: string, query: string) => find(mode, query, "", {}).map(hit => hit.item.identity.item);
}

describe("literal filename modes", () => {
  // Hand-authored expectations for the live matcher's NFC + en-US lowercase rules.
  const find = search([
    file("alternate", "CAFÉ [a+b].v2.csv", ["A"]),
    file("exact", "Cafe\u0301 [A+B].v2.TXT", ["Z"]),
    file("unaccented", "Cafe [A+B].v2.txt"),
    file("other", "Café [A-B].v2.txt"),
    file("dot", ".env"),
    file("dotSuffix", ".env.local"),
    file("short", "😀"),
    file("repeated", "😀aaaaa.txt"),
    file("collision", "😀aaab.txt"),
    file("sharp", "Straße.pdf"),
    file("dotted", "İzmir.doc"),
  ]);

  it("preserves punctuation, accents and case-fold distinctions", () => {
    expect(find("filename_exact", "CAFÉ [a+b].V2.txt")).toEqual(["exact"]);
    expect(find("filename_exact", "STRASSE.pdf")).toEqual([]);
    expect(find("filename_exact", "izmir.doc")).toEqual([]);
    expect(find("filename_exact", "i\u0307zmir.doc")).toEqual(["dotted"]);
    expect(find("filename_contains", "fe\u0301 [a+")).toEqual(["alternate", "exact"]);
  });

  it("strips only the last non-leading dot suffix on both sides, preferring exact names", () => {
    expect(find("filename_stem", "café [a+b].v2.txt")).toEqual(["exact", "alternate"]);
    expect(find("filename_stem", "café [a+b].v2.pdf")).toEqual(["alternate", "exact"]);
    expect(find("filename_stem", ".env")).toEqual(["dot", "dotSuffix"]);
    expect(find("filename_stem", ".other")).toEqual([]);
  });

  it("verifies the entire fragment after shared or repeated trigrams and handles short queries", () => {
    expect(find("filename_contains", "😀")).toEqual(["short", "repeated", "collision"]);
    expect(find("filename_contains", "😀aaaa")).toEqual(["repeated"]);
    expect(find("filename_contains", "aaaa")).toEqual(["repeated"]);
    expect(find("filename_contains", "+")).toEqual(["alternate", "unaccented", "exact"]);
    expect(find("filename_contains", "zzzz")).toEqual([]);
  });
});

it("keeps literal numeric fragments but requires identical ranked runs without integer conversion", () => {
  const serial = "980719925474099312345678901234567890";
  const find = search([
    file("near", "Ref-007-980719925474099312345678901234567891.txt", ["B"]),
    file("merged", "Ref-007" + serial + ".txt", ["C"]),
    file("plain", "Ref-7-" + serial + ".txt", ["D"]),
    file("exact", "Ref-007-" + serial + ".txt", ["Z"]),
    file("extra", "Ref-007-" + serial + "-2.txt", ["E"]),
    file("arabic", "Ref-٠٠٧-" + serial + ".txt", ["F"]),
    file("extraZero", "Ref-0007-" + serial + ".txt", ["G"]),
  ]);
  const q = "ref-007-" + serial;
  expect(find("filename_exact", q + ".txt")).toEqual(["exact"]);
  expect(find("filename_stem", q)).toEqual(["exact"]);
  expect(find("filename_contains", "007")).toEqual(["near", "merged", "extra", "extraZero", "exact"]);
  expect(find("filename_contains", q)).toEqual(["extra", "exact"]);
  expect(find("filename_ranked", q)).toEqual(["exact"]);
  expect(find("filename_ranked", "ref-٠٠٧-" + serial)).toEqual(["arabic"]);
});

it("filters aliases before physical deduplication and orders ties independently of insertion order", () => {
  const name = "Log.PDF";
  const rows: Item[] = [
    file("shared", name, ["Docs/Z", "Archive", "Docs/A", "Docs"], "site"),
    file("shared", name, ["Docs"], "home", Date.parse(end) - 1),
    file("nested", name, ["Docs/B"]),
    file("sibling", name, ["Docs2"]),
    file("early", name, ["Docs"], "home", Date.parse(start) - 1),
    file("late", name, ["Docs"], "home", Date.parse(end)),
    file("suffix", "Log.PDF.bak", ["Docs"]),
    { ...file("folder", name, ["Docs"]), kind: "folder" },
  ];
  for (const input of [rows, [...rows].reverse()]) {
    const find = filenameIndex(input);
    const run = (path: string, directOnly: boolean) => find("filename_contains", "log", path,
      { directOnly, fileExtension: "pdf", modifiedAfter: start, modifiedBefore: end })
      .map(({ item: { identity }, path }) => [identity.drive, identity.item, path]);
    expect(run("Docs", false)).toEqual([
      ["site", "shared", "Docs/A/Log.PDF"], ["home", "nested", "Docs/B/Log.PDF"],
      ["home", "shared", "Docs/Log.PDF"],
    ]);
    expect(run("Docs", true)).toEqual([
      ["home", "shared", "Docs/Log.PDF"], ["site", "shared", "Docs/Log.PDF"],
    ]);
    expect(run("", true)).toEqual([]);
    expect(run("Archive", true)).toEqual([["site", "shared", "Archive/Log.PDF"]]);
  }
});

describe("ranked filename quality", () => {
  it("uses only eligible folder context alongside filename fragments and one typo", () => {
    const find = filenameIndex([file("a", "Annual-InvoiceSummary.pdf", ["Other", "Finance"]),
      file("b", "Annual-InvoiceSummary.pdf", ["Other"]), file("c", "Unrelated.pdf", ["Finance"])]);
    expect(find("filename_ranked", "finance inv summary", "", {})).toEqual([
      expect.objectContaining({ path: "Finance/Annual-InvoiceSummary.pdf" }),
      expect.objectContaining({ path: "Other/Annual-InvoiceSummary.pdf" })]);
    expect(find("filename_ranked", "finance annula", "", {})).toHaveLength(1);
    expect(find("filename_ranked", "finance annula", "Other", {})).toEqual([]);
    expect(find("filename_ranked", "finance", "", {}).map(hit => hit.item.identity.item)).toEqual(["a", "c"]);
    expect(find("filename_ranked", "finance", "Other", {})).toEqual([]);
  });

  it("orders path, name, stem, all terms, mixed, folder, partial and one edit across variants", () => {
    const find = filenameIndex([
      file("edit", "annual accounts reviev.pdf"),
      file("partial", "annual accounts.pdf"),
      file("folder", "Final.pdf", ["Annual Accounts Review"]),
      file("mixed", "Review.pdf", ["Annual Accounts"]),
      file("all", "Review_Annual-Accounts notes.pdf"),
      file("stem", "Annual Accounts Review.pdf"),
      file("exact", "Annual Accounts Review"),
      file("path", "Summary.pdf", ["Z"]),
    ]);
    const result = find("filename_ranked", "annual accounts review", "", {}, ["/z/summary.pdf"]);
    expect(result.map(hit => hit.item.identity.item)).toEqual([
      "path", "exact", "stem", "all", "mixed", "folder", "partial", "edit",
    ]);
  });

  it("finds folder-only evidence in repetitive archives with stable authorized ties", () => {
    const rows = Array.from({ length: 30 }, (_, i) =>
      file(String(i), "Final.pdf", ["Example Co/Annual Accounts/" + (2000 + i)]));
    rows.push(file("copy", "Final.pdf", ["Excluded", "Example Co/Annual Accounts/2024/Z"]));
    for (const input of [rows, [...rows].reverse()]) {
      const find = filenameIndex(input);
      const hits = find("filename_ranked", "2024 annual accounts example co", "Example Co", {});
      expect(hits.map(hit => hit.path)).toEqual([
        "Example Co/Annual Accounts/2024/Final.pdf", "Example Co/Annual Accounts/2024/Z/Final.pdf",
      ]);
    }
  });

  it("joins compounds but does not drop short identifiers, years or duplicate partial evidence", () => {
    const find = search([file("compound", "Heat-map.pdf"), file("other", "XY-2023 Annual Accounts.pdf")]);
    expect(find("filename_ranked", "heatmap")).toEqual(["compound"]);
    expect(find("filename_ranked", "Y-2023 Annual Accounts")).toEqual([]);
    expect(find("filename_ranked", "XZ-2023 Annual Accounts")).toEqual([]);
    expect(find("filename_ranked", "XY-2024 Annual Accounts")).toEqual([]);
    expect(find("filename_ranked", "annual annual missing")).toEqual([]);
  });
  it("orders exact, stem, substring, normalized, reordered and one-edit matches before path", () => {
    const find = search([
      file("swap", "Müller Prjoect.txt", ["A"]),
      file("reordered", "Project Müller.txt", ["B"]),
      file("ascii", "Mueller_Project.txt", ["C"]),
      file("accent", "Muller-Project.txt", ["D"]),
      file("substring", "Old Müller Project.txt", ["E"]),
      file("stem", "Müller Project.txt", ["F"]),
      file("exact", "Müller Project", ["Z"]),
      file("two", "Müller Prjct.txt"),
    ]);
    expect(find("filename_ranked", "müller project")).toEqual([
      "exact", "stem", "substring", "ascii", "accent", "reordered", "swap",
    ]);
  });

  it("accepts one insertion, deletion or substitution but not edits to short tokens", () => {
    const find = search([
      file("insert", "Atlaxs map.pdf", ["B"]),
      file("delete", "Atls map.pdf", ["A"]),
      file("replace", "Atlus map.pdf", ["C"]),
      file("short", "Atlas mop.pdf"),
      file("both", "Atlus mop.pdf"),
    ]);
    expect(find("filename_ranked", "Atlas map")).toEqual(["delete", "insert", "replace"]);
  });

  it("recognizes a substitution even if the edited token sorts past an unchanged token", () => {
    const find = search([file("one", "Dravo Delta.txt"), file("two", "Dravo Della.txt")]);
    expect(find("filename_ranked", "Bravo Delta")).toEqual(["one"]);
  });
});

it("matches adjoining compound parts inside longer stems, not across gaps, identifiers or extensions", () => {
  const find = search([
    file("split", "Old Water-Filter Manual.pdf"),
    file("gap", "Water New Filter.pdf"),
    file("suffix", "Old Water.filter"),
    file("short", "Old AB Filter.pdf"),
    file("year", "Water Filter 2024.pdf"),
  ]);
  expect(find("filename_ranked", "waterfilter manual")).toEqual(["split"]);
  expect(find("filename_ranked", "waterfilter")).toEqual(["split", "year"]);
  expect(find("filename_ranked", "abfilter")).toEqual([]);
  expect(find("filename_ranked", "waterfilter 2023")).toEqual([]);
  expect(find("filename_exact", "waterfilter")).toEqual([]);
});

it("combines distinct stem terms only as a last resort for unconstrained ranked variants", () => {
  const find = filenameIndex([
    file("combined", "Turbine alignment.pdf", ["Site"]),
    file("strong", "Rotor alignment guide.pdf", ["Site"]),
    file("duplicate", "Turbine turbine.pdf", ["Site"]),
    file("wrong-folder", "Turbine alignment.pdf", ["Other"]),
    file("numbered", "Turbine alignment 2024.pdf", ["Site"]),
    file("extension", "Turbine.alignment", ["Site"]),
  ]);
  const run = (query: string, variant: string, mode = "filename_ranked", filters = {}) =>
    find(mode, query, "Site", filters, [variant]).map(hit => hit.item.identity.item);
  const a = "turbine service schedule", b = "rotor alignment guide";
  expect(run(a, b)).toEqual(["strong", "combined"]);
  expect(run(a, b, "filename_exact")).toEqual([]);
  expect(run(a, b, "filename_ranked", { fileExtension: "xlsx" })).toEqual([]);
  for (const suffix of [" XY", " 2023", "/manual"])
    expect(run(a + suffix, b + suffix)).toEqual([]);
});

it("requires a separate literal anchor for split compounds across variants", () => {
  const find = filenameIndex([
    file("joined", "Mainboard repair.pdf"),
    file("split", "Main Board repair.pdf"),
    file("gap", "Main old Board repair.pdf"),
    file("suffix", "Repair Main.board"),
    file("number", "Main Board repair 2025.pdf"),
    file("overlap", "Main Board.pdf"),
  ]);
  const run = (variant: string) => find("filename_ranked", "mainboard replacement options", "", {}, [variant])
    .map(hit => hit.item.identity.item);
  expect(run("electronics repair estimate")).toEqual(["joined", "split"]);
  expect(run("electronics main estimate")).not.toContain("overlap");
});

it("pairs a complete stem with a distinct direct parent only within the selected alias", () => {
  const find = filenameIndex([
    file("target", "Repairs.pdf", ["Site/Küche", "Other/Warehouse"]),
    file("ancestor", "Repairs.pdf", ["Site/Küche/Storage"]),
    file("duplicate", "Repairs.pdf", ["Site/Repairs"]),
    file("partial", "Repairs extra.pdf", ["Site/Küche"]),
    file("year", "Repairs.pdf", ["Site/2025/Küche"]),
  ]);
  const run = (folder: string) => find("filename_ranked", folder + " records archive", "Site", {},
    ["repairs document copy"]).map(hit => hit.item.identity.item);
  expect(run("Kuche")).toEqual(["target"]);
  expect(run("Kuche storage")).toContain("ancestor");
  expect(run("Warehouse")).toEqual([]);
  expect(run("Küche 2024")).toEqual([]);
});

it("breaks mixed ties by complete literal stem coverage without dropping qualified siblings", () => {
  const rows = [
    file("all", "Annual Audit Harbor Notes.pdf"),
    file("extra", "Annual Audit Appendix.pdf", ["Harbor"]),
    file("repeat", "Annual Annual.pdf", ["Harbor Audit"]),
    file("b", "Audit Annual.pdf", ["Harbor"]),
    file("a", "Annual Audit.pdf", ["Harbor"]),
    file("folder", "Final.pdf", ["Harbor Annual Audit"]),
  ];
  for (const input of [rows, [...rows].reverse()]) {
    const hits = filenameIndex(input)("filename_ranked", "harbor audit annual", "", {});
    expect(hits.map(hit => hit.item.identity.item)).toEqual(["all", "a", "b", "repeat", "extra", "folder"]);
  }
});

it("does not let variants drop, reorder or substitute primary numeric constraints", () => {
  const find = filenameIndex([
    file("correct", "Rechnung 007 2025.pdf"),
    file("old", "Rechnung 007 2024.pdf"),
    file("short", "Rechnung 7 2025.pdf"),
    file("reversed", "Rechnung 2025 007.pdf"),
  ]);
  const run = (variants: string[]) =>
    find("filename_ranked", "invoice 007 2025", "", {}, variants).map(hit => hit.item.identity.item);
  expect(run(["Rechnung", "Rechnung 007 2024", "Rechnung 7 2025", "Rechnung 2025 007"])).toEqual(["correct"]);
  const years = filenameIndex([file("old", "Rechnung 2024.pdf"), file("new", "Rechnung 2025.pdf")]);
  expect(years("filename_ranked", "invoice 2025", "", {}, ["Rechnung", "Rechnung 2024"])).toEqual([]);
  expect(years("filename_ranked", "invoice 2025", "", {}, ["Rechnung 2025"]).map(h => h.path))
    .toEqual(["Rechnung 2025.pdf"]);
  expect(run(["Rechnung", "Rechnung 007 2025"])).toEqual(["correct"]);
});

describe("bounded compound evidence", () => {
  it("recognizes linking elements only between adjacent substantial stem tokens", () => {
    const find = search([
      file("exact", "Arbeitsplatz.pdf"), file("split", "Alter Arbeit-Platz.pdf"),
      file("gap", "Arbeit neu Platz.pdf"), file("suffix", "Alt Arbeit.platz"),
      file("folder", "Platz.pdf", ["Arbeit"]), file("short", "Alt ABC Platz.pdf"),
      file("plural", "Kinder-Garten Notiz.pdf"), file("singular", "Kind Garten Notiz.pdf"),
    ]);
    expect(find("filename_ranked", "Arbeitsplatz")).toEqual(["exact", "split"]);
    expect(find("filename_ranked", "abcsplatz")).toEqual([]);
    expect(find("filename_ranked", "kindergarten notiz")).toEqual(["plural", "singular"]);
    expect(find("filename_contains", "Arbeitsplatz")).toEqual(["exact"]);
  });

  it("accepts one inflected query noun against a whole stem token, not arbitrary prefixes", () => {
    const find = search([
      file("plain", "Wald Bericht 007.pdf"), file("longer", "Wald Berichtsteil 007.pdf"),
      file("wrong", "Wald Bericht 7.pdf"), file("parent", "Wald 007.pdf", ["Bericht"]),
      file("suffix", "Wald 007.bericht"),
    ]);
    expect(find("filename_ranked", "Berichten 007")).toEqual(["plain"]);
    expect(find("filename_ranked", "Berichtung 007")).toEqual([]);
  });

  it("pools two distinct complete terms inside one compound only for unconstrained variants", () => {
    const rows = [
      file("literal", "Garten Pflege.pdf"), file("joined", "Gartenpflege.pdf"),
      file("longer", "Gartenpflegeplan.pdf"), file("bridge", "Arbeitsplatz.pdf"),
      file("repeat", "Gartengarten.pdf"), file("number", "Gartenpflege 42.pdf"),
      file("extension", "Extra.gartenpflege"), file("elsewhere", "Gartenpflege.pdf", ["Elsewhere"]),
    ];
    for (const input of [rows, [...rows].reverse()]) {
      const find = filenameIndex(input);
      const run = (suffix = "") => find("filename_ranked", "garten arbeit farben" + suffix, "",
        { directOnly: true }, ["pflege platz liste" + suffix]).map(h => h.item.identity.item);
      expect(run()).toEqual(["literal", "joined", "bridge"]);
      for (const suffix of [" AB", " 007", "/liste"]) expect(run(suffix)).toEqual([]);
    }
  });
});

describe("receipt discovery: modification is not document evidence", () => {
  const rows = [
    file("oct", "Parking October.pdf", ["Bills"], "home", 10),
    file("nov", "Garage November.JPG", ["Bills"], "home", 20),
    file("dec", "IMG_4837.jpg", ["Bills", "Bills/Copy"], "home", 30),
    file("sep", "scan.pdf", ["Bills"], "home", 40),
    file("photo", "IMG_2000.jpg", ["Bills"], "home", 5),
    file("excluded", "Parking.txt", ["Bills"], "home", 50),
    file("other", "IMG_0001.jpg", ["Other"], "home", 60),
  ];
  const options = { fileExtensions: ["pdf", "jpg"], sortBy: "modified_desc" as const,
    includeRecentUnmatched: true, pageSize: 4 };
  const discover = (data: Item[]) => filenameIndex(data)("filename_ranked", "parking", "Bills", options, ["garage"]);
  it("reserves space for both groups and does not lose the tail", () => {
    const hits = discover(rows);
    expect(hits.map(h => h.item.identity.item)).toEqual(["nov", "oct", "sep", "dec", "photo"]);
    expect(hits.map(h => h.score === Infinity)).toEqual([false,false,true,true,true]);
    expect(discover([...rows].reverse())).toEqual(hits);
  });
  it("keeps unrelated files opt-in only", () => {
    const hits = filenameIndex(rows)("filename_ranked", "parking", "Bills",
      { ...options, includeRecentUnmatched: false }, ["garage"]);
    expect(hits.map(h => h.item.identity.item)).toEqual(["nov","oct"]);
  });
});

it("uses a rare whole anchor shared across variants, never fragments or repeated stem words", () => {
  const rows = [
    file("rare", "Telescope notes.pdf", ["B", "A"]),
    file("prefix", "Telescopes.pdf"), file("suffix", "Other.telescope"),
    file("repeat", "TelescopeX TelescopeX.pdf"), file("number", "Spectrometer 2025.pdf"),
    file("common1", "Equipment notes.pdf"), file("common2", "Equipment.pdf"),
    file("single", "Calibrator.pdf"),
  ];
  for (const input of [rows, [...rows].reverse()]) {
    const find = filenameIndex(input);
    const run = (word: string, suffix = "") => find("filename_ranked", word + " maintenance" + suffix,
      "", {}, [word + " inspection" + suffix]).map(hit => hit.path);
    expect(run("telescope")).toEqual(["A/Telescope notes.pdf"]);
    for (const word of ["equipment", "telescopex", "spectrometer"]) expect(run(word)).toEqual([]);
    for (const suffix of [" XY", " 007", "/report"]) expect(run("telescope", suffix)).toEqual([]);
    expect(find("filename_ranked", "calibrator maintenance", "", {}, ["device inspection"])).toEqual([]);
  }
});

it("ranks corroborated rare filename evidence above directory noise but below exact stems", () => {
  const find = filenameIndex([
    file("folder", "Other.pdf", ["Seismograph field notes"]),
    file("rare", "Seismograph field.pdf"), file("stem", "Device ledger.pdf"),
  ]);
  expect(find("filename_ranked", "seismograph field notes", "", {},
    ["seismograph service manual", "device ledger"]).map(h => h.item.identity.item))
    .toEqual(["stem", "rare", "folder"]);
});

it("supports linked compounds with an independent stem or direct parent on the eligible alias", () => {
  const find = filenameIndex([
    file("anchor", "Arbeit Platz Plan.pdf", ["Site"]),
    file("parent", "Arbeit Platz.pdf", ["Site/Plan"]),
    file("wrong", "Arbeit Platz.pdf", ["Site/Other", "Else/Plan"]),
    file("gap", "Arbeit alt Platz.pdf", ["Site/Plan"]),
    file("number", "Arbeit Platz.pdf", ["Site/2025/Plan"]),
  ]);
  expect(find("filename_ranked", "arbeitsplatz records archive", "Site", {},
    ["plan document notes"]).map(h => h.item.identity.item)).toEqual(["anchor", "parent"]);
});
