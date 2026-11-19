import { byId } from "../shared/dom";
import { samePath } from "../shared/text";
import { agentGetCatalog, agentHealth, agentWatchFolder } from "./agentClient";
import { parseCatalog, saveSession } from "./catalog";
import { folderPath, notifyChange, pushCatalogToAgent, say, session, sync } from "./state";

/**
 * Register the project folder with the agent and load its catalog from disk.
 * The folder on disk is the source of truth, so this uses saveSession (not commit)
 * and never overwrites the file with the add-in's copy.
 */
export async function autoLinkProject(): Promise<boolean> {
  const folder = folderPath();
  if (!folder) {
    say("Save this document to a local folder (or type the project folder path) so the project can be found.");
    return false;
  }
  const watch = await agentWatchFolder(folder);
  if (!watch.ok) {
    say(watch.error || "Watcher not reachable.");
    return false;
  }
  const res = await agentGetCatalog(folder);
  if (!res.ok || !res.catalog) {
    say(res.error || "Could not load the project catalog.");
    return false;
  }

  const parts = folder.split("\\");
  session.folderName = parts[parts.length - 1] || folder;

  if (res.exists) {
    session.catalog = parseCatalog(JSON.stringify(res.catalog));
    say(`Loaded project (${session.catalog.anchors.length} anchors, ${session.catalog.links.length} links).`);
  } else if (session.catalog.anchors.length > 0 || session.catalog.links.length > 0) {
    // Created while the agent was off: write it out now instead of losing it.
    void pushCatalogToAgent();
    say("Saved this project's catalog to the project folder.");
  } else {
    say("New project: create anchors and links and they are saved to the folder automatically.");
  }

  saveSession(session);
  notifyChange();
  sync.lastValuesJson = ""; // refresh the open document on the next poll
  return true;
}

export async function refreshAutoUpdateStatus(): Promise<void> {
  const el = byId("auto-update-status");
  if (!el) {
    return;
  }
  const health = await agentHealth();
  if (!health.ok) {
    el.textContent = "Auto-update: off — start the Project Links agent (ProjectLinks.Agent.exe)";
    return;
  }
  const folder = folderPath();
  if (!folder) {
    el.textContent = "Auto-update: watcher running — set project folder path if not detected";
    return;
  }
  const watching = (health.watching || []).some((f) => samePath(f, folder));
  el.textContent = watching
    ? `Auto-update: on for ${folder}`
    : `Auto-update: watcher running (registering ${folder})…`;
}

export async function silentRegisterProject(): Promise<void> {
  const folder = folderPath();
  if (folder) {
    await agentWatchFolder(folder);
  }
  await refreshAutoUpdateStatus();
}
