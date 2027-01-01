import { Value } from "typebox/value";
import { expect } from "vitest";
import { matrix } from "../capability-matrix.js";

export function checkFilingExamples(guide: string, tools: Record<string, any>) {
  return [...guide.matchAll(/```json\n([\s\S]*?)\n```/g)].map(([, json]) => {
    const entries = Object.entries(JSON.parse(json));
    expect(entries).toHaveLength(1);
    const [name, params] = entries[0] as [string, Record<string, any>];
    const route = params.action ? name + "." + params.action : name;
    expect(matrix.some(row => row.route === route), route).toBe(true);
    expect([...Value.Errors(tools[name].parameters, params)], route).toEqual([]);
    if (params.action === "export_message") {
      expect(params.expectedChangeKey, "export_message requires expectedChangeKey").toBeTruthy();
      expect(params.messageId).toBeTruthy();
    }
    return { name, params };
  });
}

// Prose has no executable schema. Pin safety-critical instructions independently.
export function checkSyncGuide(guide: string) {
  const row = matrix.find(r => r.route === "outlook_mail_write.sync_attachments")!;
  const paragraph = guide.split("\n\n").find(p => p.includes("outlook_mail_write sync_attachments"))!;
  for (const grant of row.grants) expect(paragraph).toMatch(new RegExp("\\b" + grant + "\\b"));
  expect(paragraph).toMatch(/Preview first.*apply:true.*preview binding.*critical approval/s);
  expect(paragraph).toContain("Do not retry uploads");
}

export function inventory(tools: Map<string, any>): string[] {
  return [...tools].flatMap(([name, tool]) => {
    const field = tool.parameters.properties.action;
    return field ? (field.anyOf ?? [field]).map((v: any) => name + "." + v.const) : [name];
  });
}
