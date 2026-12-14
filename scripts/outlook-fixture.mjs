// Deterministic conversation adapter for synthetic tests only. Read decisions
// from the shipped guide, not from a duplicate set of expected outcomes.
export function guide(markdown) {
  const rows = markdown.split("\n").filter(line => line.startsWith("| "))
    .map(line => line.slice(2, -2).split(" | "));
  return (step, facts) => {
    const row = rows.find(([key, condition]) => key === step &&
      (condition === "otherwise" || facts[condition] === true));
    if (!row) throw new Error("Missing guide decision: " + step);
    return row[2];
  };
}

// A small controlled vocabulary for the bilingual fixture corpus, not an
// intent classifier or an assertion about model routing.
export function intent(prompt, decide) {
  const text = prompt.toLowerCase();
  const contains = (...words) => words.some(word => text.includes(word));
  const calendar = contains("calendar", "kalender") && contains("find", "suche");
  const forwarding = contains("forward", "weiter");
  const reply = contains("reply", "antwort");
  const revision = contains("shorten", "kürze") && contains("draft", "entwurf");
  return decide("route", {
    "unrelated request": !contains("outlook") || !calendar && !forwarding && !reply && !revision ||
      contains("chat reply", "task reminder", "wetter", "forecast", "kalenderfarbe"),
    "calendar time search": calendar,
    "forward mail": forwarding,
    "answer mail": reply,
    "existing draft follow-up": revision,
  });
}
