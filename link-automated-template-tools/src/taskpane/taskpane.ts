/* global document, Office */

import { initImagesView } from "./imagePopulate";
import { initProjectDataView } from "./projectData";
import { initDataLinkingView } from "./dataLinking";
import { initNavigation, showView } from "./navigation";

/**
 * Shows the task pane once Office has loaded the add-in.
 * `info` is the host Office reports for this session.
 * Returns nothing.
 */
function startTaskPane(info: { host: Office.HostType }): void {
  const supported =
    info.host === Office.HostType.Word ||
    info.host === Office.HostType.PowerPoint ||
    info.host === Office.HostType.Excel;

  if (!supported) {
    return;
  }

  if (Office.context.requirements.isSetSupported("TaskPaneApi", "1.1")) {
    const officeWithTaskPaneApi = Office as typeof Office & {
      extensionLifeCycle: {
        taskpane: {
          setWidth(width: number): void;
        };
      };
    };
    officeWithTaskPaneApi.extensionLifeCycle.taskpane.setWidth(425);
  }

  const sideload = document.getElementById("sideload-msg");
  const appBody = document.getElementById("app-body");
  if (sideload) {
    sideload.style.display = "none";
  }
  if (appBody) {
    appBody.style.display = "block";
  }

  initNavigation();
  initImagesView();
  initProjectDataView();
  initDataLinkingView();
  showView("home");
}

Office.onReady(startTaskPane);
