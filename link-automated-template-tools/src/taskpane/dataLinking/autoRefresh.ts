/* global Office, window, console */
import { agentGetValues } from "./agentClient";
import { refreshOpenDocument, isLinkHost } from "./anchors";
import { currentDocPath, folderPath, say, session, sync } from "./state";

let pollTimer: number | undefined;
let pollBusy = false;

/** Start polling the agent (once). Safe to call repeatedly. */
export function startAutoRefresh(): void {
  if (pollTimer === undefined) {
    pollTimer = window.setInterval(() => void tick(), 3000);
  }
}

/**
 * Every few seconds: ask the agent for current anchor values (read from the saved source files)
 * and, if anything changed, update the linked fields in the open document. The agent can't write
 * a file that Word has open, so the add-in does it from inside Office.
 */
async function tick(): Promise<void> {
  const folder = folderPath();
  const doc = currentDocPath();
  if (pollBusy || !isLinkHost(Office.context.host) || !folder || !doc) {
    return;
  }
  pollBusy = true;
  try {
    const res = await agentGetValues(folder);
    if (!res.ok || !res.values) {
      return;
    }
    const json = JSON.stringify(res.values);
    if (json === sync.lastValuesJson) {
      return;
    }
    sync.lastValuesJson = json;
    const updated = await refreshOpenDocument(session.catalog, doc, new Map(Object.entries(res.values)));
    if (updated > 0) {
      say(`Auto-updated ${updated} field(s) at ${new Date().toLocaleTimeString()}.`);
    }
  } catch (error) {
    console.error(error);
  } finally {
    pollBusy = false;
  }
}
