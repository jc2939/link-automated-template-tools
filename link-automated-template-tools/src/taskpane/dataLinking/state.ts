/* global Office */
import { setStatus } from "../shared/dom";
import { samePath } from "../shared/text";
import { agentSaveCatalog, agentWatchFolder } from "./agentClient";
import {
  emptyCatalog,
  guessProjectFolderFromUrl,
  guessRelPathFromUrl,
  loadSession,
  saveSession,
} from "./catalog";
import type { DataLinkingSession } from "./types";

/** The one shared piece of mutable state for this feature (was module-level `let`s in the old file). */
export const session: DataLinkingSession = {
  folderName: "",
  catalog: emptyCatalog(),
  currentDocRelPath: "",
  projectFolderPath: "",
};

/** Last anchor values pushed into the open document. "" forces the next poll to refresh. */
export const sync = { lastValuesJson: "" };

export const say = (message: string): void => setStatus("linking-status", message);

// The view registers its render function here, so logic files never import the UI (no cycles).
let onChange: () => void = () => {};
export function setOnChange(fn: () => void): void {
  onChange = fn;
}
export function notifyChange(): void {
  onChange();
}

export function openDocUrl(): string | undefined {
  return Office.context.document?.url;
}

/** The open file's name inside the project: typed value first, else guessed from its URL. */
export function currentDocPath(): string {
  return session.currentDocRelPath || guessRelPathFromUrl(openDocUrl());
}

export function folderPath(): string {
  return session.projectFolderPath.trim();
}

/** Load the saved session, then let the open document's location override it. */
export function restoreSession(): void {
  const saved = loadSession();
  if (saved) {
    Object.assign(session, saved);
  }

  const guessedDoc = guessRelPathFromUrl(openDocUrl());
  if (guessedDoc) {
    session.currentDocRelPath = guessedDoc;
  }

  const guessedFolder = guessProjectFolderFromUrl(openDocUrl());
  if (guessedFolder && !samePath(guessedFolder, session.projectFolderPath)) {
    // A different project than last time: forget the old catalog; the right one loads from disk.
    session.projectFolderPath = guessedFolder;
    session.catalog = emptyCatalog();
    session.folderName = "";
  }
}

/** Write the catalog into the project folder through the C# agent (a task pane can't write files). */
export async function pushCatalogToAgent(): Promise<void> {
  const folder = folderPath();
  if (!folder) {
    return;
  }
  const watch = await agentWatchFolder(folder); // the agent only writes into registered folders
  if (!watch.ok) {
    say(`Could not reach the agent: ${watch.error}`);
    return;
  }
  const result = await agentSaveCatalog(folder, session.catalog);
  if (!result.ok) {
    say(`Could not save the catalog to the project folder: ${result.error}`);
    return;
  }
  sync.lastValuesJson = ""; // new links get their values on the next poll
}

/** Save locally, push to the agent, re-render, and optionally show a message. Use after any catalog edit. */
export function commit(message?: string): void {
  saveSession(session);
  void pushCatalogToAgent();
  notifyChange();
  if (message) {
    say(message);
  }
}
