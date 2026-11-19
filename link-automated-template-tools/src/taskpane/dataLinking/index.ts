import { byId } from "../shared/dom";
import { onViewShown } from "../navigation";
import { startAutoRefresh } from "./autoRefresh";
import {
  handleClearCatalog,
  handleCreateAnchor,
  handleDownloadCatalog,
  handleInsertLink,
  handleRefreshThisDocument,
} from "./actions";
import { emptyCatalog, saveSession } from "./catalog";
import { autoLinkProject, silentRegisterProject } from "./project";
import { renderDataLinking } from "./render";
import { restoreSession, session, setOnChange } from "./state";
import { samePath } from "../shared/text";

function bindButton(id: string, handler: () => void): void {
  const el = byId(id);
  if (el) el.onclick = handler;
}

function bindInputs(): void {
  const docInput = byId<HTMLInputElement>("current-doc-path");
  if (docInput) {
    docInput.oninput = () => {
      session.currentDocRelPath = docInput.value.trim();
      saveSession(session); // local only: the doc name isn't part of the catalog
    };
  }

  const folderInput = byId<HTMLInputElement>("project-folder-path");
  if (folderInput) {
    // "change" fires on blur/Enter, not every keystroke.
    folderInput.onchange = () => {
      const next = folderInput.value.trim();
      if (!samePath(next, session.projectFolderPath)) {
        session.catalog = emptyCatalog(); // different project: load its catalog from disk
      }
      session.projectFolderPath = next;
      saveSession(session);
      void autoLinkProject().then(startAutoRefresh);
    };
  }
}

export function initDataLinkingView(): void {
  restoreSession();
  setOnChange(renderDataLinking);
  onViewShown("linking", renderDataLinking);

  bindInputs();
  bindButton("create-anchor", () => void handleCreateAnchor());
  bindButton("insert-link", () => void handleInsertLink());
  bindButton("refresh-this-doc", () => void handleRefreshThisDocument());
  bindButton("clear-catalog", handleClearCatalog);
  bindButton("download-catalog", () => {
    handleDownloadCatalog();
    void silentRegisterProject();
  });

  renderDataLinking();
  void autoLinkProject().then(startAutoRefresh);
}

