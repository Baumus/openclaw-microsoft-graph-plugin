import { DatabaseSync } from "node:sqlite";
import { expect, it } from "vitest";
import { createMailAssignmentDueStore } from "./mail-assignment-due.js";

it("reserves a bounded due batch, lets the next assignment through, and drops removed entries", () => {
  using db = new DatabaseSync(":memory:");
  const queue = createMailAssignmentDueStore(db);
  for (const id of ["one", "two", "three"]) expect(queue.add(id, 50, 100)).toBe(true);
  expect(queue.add("one", 0, 100)).toBe(false);
  expect(queue.takeDue(49, 2)).toEqual([]);
  expect(queue.takeDue(50, 2).sort()).toEqual(["one", "three"]);
  expect(createMailAssignmentDueStore(db).takeDue(50, 2)).toEqual(["two"]);
  expect(queue.takeDue(50, 2)).toEqual([]);
  queue.remove("two");
  expect(queue.takeDue(150, 8).sort()).toEqual(["one", "three"]);
  expect(() => queue.takeDue(150, 9)).toThrow("invalid_assignment_tick_bound");
});
