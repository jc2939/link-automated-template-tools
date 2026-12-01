/* global document */
import { byId, escapeHtml, makeButton } from "../shared/dom";
import { removeAnchor, removeLink } from "./actions";
import { refreshAutoUpdateStatus } from "./project";
import { session } from "./state";

function listItem(titleHtml: string, metaHtml: string, onRemove: () => void): HTMLElement {
  const item = document.createElement("div");
  item.className = "list-item";
  const body = document.createElement("div");
  body.className = "list-item-body";
  body.innerHTML = `<strong>${titleHtml}</strong><div class="meta">${metaHtml}</div>`;
  item.append(body, makeButton("Remove", "remove-btn", onRemove));
  return item;
}

function emptyItem(text: string): HTMLElement {
  const item = document.createElement("div");
  item.className = "list-item";
  const body = document.createElement("div");
  body.className = "list-item-body";
  body.textContent = text;
  item.appendChild(body);
  return item;
}

function renderHeader(): void {
  const label = byId("linking-folder-label");
  if (label) {
    label.textContent = session.folderName
      ? `Project folder: ${session.projectFolderPath || session.folderName}`
      : "No project loaded yet.";
  }
  const doc = byId<HTMLInputElement>("current-doc-path");
  if (doc && doc.value !== session.currentDocRelPath) doc.value = session.currentDocRelPath;
  const folder = byId<HTMLInputElement>("project-folder-path");
  if (folder && folder.value !== session.projectFolderPath) folder.value = session.projectFolderPath;
}

function renderAnchorSelect(): void {
  const select = byId<HTMLSelectElement>("anchor-select");
  if (!select) return;
  select.innerHTML = "";
  const anchors = session.catalog.anchors;
  if (anchors.length === 0) {
    select.add(new Option("No anchors yet", ""));
    return;
  }
  anchors.forEach((a) => select.add(new Option(`${a.label} (${a.sourceRelPath}#${a.anchorId})`, a.id)));
}

function renderAnchorList(): void {
  const list = byId("anchor-list");
  if (!list) return;
  list.innerHTML = "";
  session.catalog.anchors.forEach((a) => {
    list.appendChild(
      listItem(escapeHtml(a.label), `${escapeHtml(a.sourceRelPath)} · ${escapeHtml(a.anchorId)}`, () => removeAnchor(a.id))
    );
  });
}

function renderLinkList(): void {
  const list = byId("link-list");
  if (!list) return;
  list.innerHTML = "";
  if (session.catalog.links.length === 0) {
    list.appendChild(emptyItem("No links yet. Insert a link into a Word template to create one."));
    return;
  }
  session.catalog.links.forEach((link) => {
    const anchor = session.catalog.anchors.find((a) => a.id === link.anchorId);
    const meta = `${escapeHtml(anchor?.label || link.anchorId)} → tag ${escapeHtml(link.targetTag)}`;
    list.appendChild(listItem(escapeHtml(link.targetRelPath), meta, () => removeLink(link.id)));
  });
}

export function renderDataLinking(): void {
  renderHeader();
  renderAnchorSelect();
  renderAnchorList();
  renderLinkList();
  void refreshAutoUpdateStatus();
}
