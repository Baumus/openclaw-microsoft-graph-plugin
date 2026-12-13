import type { createMailAssignmentDueStore } from "./mail-assignment-due.js";
import { dispatchMailAssignmentTick } from "./mail-assignment-dispatch.js";

type Authority = Parameters<typeof dispatchMailAssignmentTick>[1];
type Dependencies = Parameters<typeof dispatchMailAssignmentTick>[2];

export const outlookAssignmentMcpTool = {
  name: "tick",
  description: "Wake the Outlook assignment processor. No selectors or mail data.",
  inputSchema: { type: "object", properties: {}, additionalProperties: false },
} as const;

/** The transport must supply a current, independently verified automation
 * authority. No MCP argument or client metadata can confer that authority. */
export function createOutlookAssignmentMcpHandler(deps: Dependencies) {
  return async (name: unknown, args: unknown, authority?: Authority) => {
    try {
      if (name !== outlookAssignmentMcpTool.name || !authority) throw Error();
      const totals = await dispatchMailAssignmentTick(args === undefined ? {} : args, authority, deps);
      authority.signal.throwIfAborted();
      authority.assertCurrent();
      return { content: [{ type: "text" as const, text: JSON.stringify(totals) }] };
    } catch {
      return { isError: true, content: [{ type: "text" as const, text: "Outlook assignment tick refused or interrupted." }] };
    }
  };
}

/** Use plugin-owned cadence; the transport cannot select or reprioritize jobs. */
export function createScheduledOutlookAssignmentMcpHandler(
  due: Pick<ReturnType<typeof createMailAssignmentDueStore>, "takeDue">,
  deps: Omit<Dependencies, "listDue">,
  now = Date.now,
) {
  return createOutlookAssignmentMcpHandler({
    ...deps,
    async listDue(limit, authority) {
      authority.signal.throwIfAborted();
      authority.assertCurrent();
      return due.takeDue(now(), limit);
    },
  });
}
