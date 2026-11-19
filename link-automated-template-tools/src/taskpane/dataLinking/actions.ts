/* global Office, console, document, Blob, URL */
import { byId } from "../shared/dom";
import { ensureUnique, samePath, slugify } from "../shared/text";
import { agentGetValues } from "./agentClient";
import { anchorHostProblem, createAnchor, insertLink, isLinkHost, linkFileExtension, refreshOpenDocument } from "./anchors";
import { CATALOG_FILENAME, emptyCatalog, makeLinkId, makeTargetTag, saveSession, sourceKindFromPath, stringifyCatalog } from "./catalog";
import { commit, currentDocPath, folderPath, say, session, sync } from "./state";
import type { DataAnchor, DataLink } from "./types";

const NEED_FOLDER = "Open a saved document, or type the project folder path, first.";

export async function handleCreateAnchor(): Promise<void> {
  const labelInput = byId<HTMLInputElement>("anchor-label");
  const label = (labelInput?.value || "").trim();
  if (!label) return say("Enter an anchor name first.");
  if (!folderPath()) return say(NEED_FOLDER);

  const sourceRelPath = currentDocPath();
  if (!sourceRelPath) return say("Set “This open file” to the file’s name in the project folder (e.g. JobInfo.xlsx).");

  const kind = sourceKindFromPath(sourceRelPath);
  if (!kind) return say("Create anchor supports .xlsx, .docx, and .pptx sources.");

  const problem = anchorHostProblem(kind);
  if (problem) return say(problem);

  const anchors = session.catalog.anchors;
  const anchorKey = ensureUnique(slugify(label), anchors.map((a) => a.anchorId));
  const id = ensureUnique(slugify(label), anchors.map((a) => a.id));

  try {
    await createAnchor(kind, label, anchorKey);
    const anchor: DataAnchor = { id, label, sourceRelPath, sourceKind: kind, anchorId: anchorKey };
    anchors.push(anchor);
    session.currentDocRelPath = sourceRelPath;
    if (labelInput) labelInput.value = "";
    commit(`Created anchor “${label}” (${sourceRelPath}#${anchorKey}). Save this file so the agent can read it.`);
  } catch (error) {
    console.error(error);
    say("Could not create anchor. Select a cell, a text range, or (in PowerPoint) one shape, and try again.");
  }
}

export async function handleInsertLink(): Promise<void> {
  if (!isLinkHost(Office.context.host)) {
    return say("Insert link works in Word or PowerPoint. Open the destination file there.");
  }
  if (!folderPath()) return say(NEED_FOLDER);

  const anchorId = byId<HTMLSelectElement>("anchor-select")?.value || "";
  const anchor = session.catalog.anchors.find((a) => a.id === anchorId);
  if (!anchor) return say("Create or select an anchor first.");

  const targetRelPath = currentDocPath();
  const ext = linkFileExtension();
  if (!targetRelPath || !targetRelPath.toLowerCase().endsWith(ext)) {
    return say(`Set “This open file” to this file’s name in the folder (a ${ext} file).`);
  }

  const linkId = makeLinkId();
  const link: DataLink = { id: linkId, anchorId: anchor.id, targetRelPath, targetTag: makeTargetTag(linkId) };

  // Show the current value right away if the agent can read it; otherwise a placeholder is fine.
  const current = await agentGetValues(folderPath());
  try {
    await insertLink(link, anchor, current.values?.[anchor.id]);
    session.catalog.links.push(link);
    session.currentDocRelPath = targetRelPath;
    commit(`Inserted link to “${anchor.label}”. Save this file so the agent can update it later.`);
  } catch (error) {
    console.error(error);
    say("Could not insert link. Place the cursor in the document (or select one shape in PowerPoint) and try again.");
  }
}

export async function handleRefreshThisDocument(): Promise<void> {
  if (!isLinkHost(Office.context.host)) return say("Refresh this document works in Word and PowerPoint.");
  const folder = folderPath();
  if (!folder) return say(NEED_FOLDER);

  const target = currentDocPath();
  if (!target) return say("Set “This open file” to this document’s name in the folder.");
  if (!session.catalog.links.some((l) => samePath(l.targetRelPath, target))) {
    return say("No links for this document in the catalog.");
  }

  try {
    const res = await agentGetValues(folder);
    if (!res.ok || !res.values) return say(res.error || "Could not read values from the agent.");

    const updated = await refreshOpenDocument(session.catalog, target, new Map(Object.entries(res.values)));
    if (updated === 0) return say("No matching linked fields found in this document.");

    sync.lastValuesJson = JSON.stringify(res.values);
    const warnings = res.errors?.length ? ` (${res.errors.length} source warning(s))` : "";
    say(`Refreshed ${updated} field(s) in this document.${warnings}`);
  } catch (error) {
    console.error(error);
    say("Could not refresh this document.");
  }
}

export function handleDownloadCatalog(): void {
  const blob = new Blob([stringifyCatalog(session.catalog)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = CATALOG_FILENAME;
  a.click();
  URL.revokeObjectURL(url);
  saveSession(session);
  say(`Downloaded ${CATALOG_FILENAME}. (Normally unnecessary: the catalog is saved to the project folder automatically.)`);
}

export function handleClearCatalog(): void {
  session.catalog = emptyCatalog();
  commit("Cleared all anchors and links. The project's catalog file was emptied.");
}

/** Remove an anchor and any links that depend on it. */
export function removeAnchor(anchorId: string): void {
  const before = session.catalog.links.length;
  session.catalog.anchors = session.catalog.anchors.filter((a) => a.id !== anchorId);
  session.catalog.links = session.catalog.links.filter((l) => l.anchorId !== anchorId);
  const removed = before - session.catalog.links.length;
  commit(removed > 0 ? `Removed anchor and ${removed} link(s).` : "Removed anchor.");
}

/** Remove a single link from the catalog. Does not delete the content control in Word. */
export function removeLink(linkId: string): void {
  session.catalog.links = session.catalog.links.filter((l) => l.id !== linkId);
  commit("Removed link. Delete the field in Word if you no longer need it.");
}
