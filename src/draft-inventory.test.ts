import { it, expect } from "vitest";
import { draftInventory, withoutDraftFile, verifyDraftInventory } from "./draft-inventory.js";

const file = { id: "a", name: "same.jpg", "@odata.type": "#microsoft.graph.fileAttachment", isInline: false };
const other = { ...file, id: "b" };
const logo = { ...file, id: "c", isInline: true };
it("retains a namesake and inline asset, independent of page order", () => {
  const original = draftInventory([file, other, logo]);
  const result = withoutDraftFile(original, "a");
  verifyDraftInventory(result, draftInventory([logo, other]));
  expect(original.size).toBe(3);
  for (const rows of [[file, logo], [other], [logo, {...other, size: 5}], [logo, other, file]])
    expect(() => verifyDraftInventory(result, draftInventory(rows))).toThrow("attachment_inventory_changed");
});
it.each([{isInline:true},{isInline:undefined},{contentId:"logo"},{contentLocation:"image"},
  {"@odata.type":"#microsoft.graph.itemAttachment"},{"@odata.type":"#microsoft.graph.referenceAttachment"}])("protects %j", patch => {
  expect(() => withoutDraftFile(draftInventory([{...file,...patch}]), "a")).toThrow("protected_attachment");
});
it("rejects missing and ambiguous IDs", () => {
  expect(() => draftInventory([file, file])).toThrow("invalid_provider_response");
  expect(() => withoutDraftFile(draftInventory([file]), "b")).toThrow("attachment_not_found");
});
