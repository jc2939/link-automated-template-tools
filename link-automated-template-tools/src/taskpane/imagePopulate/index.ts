/* global console, document, Office */

import { buildImageMap } from "./imageFiles";
import { insertIntoPowerPoint } from "./powerpointImages";
import { insertIntoWord } from "./wordImages";

/**
 * Writes a status line under the Populate button.
 * `message` is the text to show the user.
 * Returns nothing.
 */
function setStatus(message: string): void {
  const status = document.getElementById("status-message");
  if (status) {
    status.innerText = message;
  }
}

/**
 * Reads the selected folder and inserts matching images into the open document.
 * There are no parameters; the folder comes from the `#folderInput` element.
 * Returns a promise that resolves when the insert finishes or an error is reported.
 */
async function handlePopulateImages(): Promise<void> {
  const input = document.getElementById("folderInput") as HTMLInputElement | null;
  if (!input?.files || input.files.length === 0) {
    setStatus("Please select a folder containing images first.");
    return;
  }

  // NEW: read the optional width in inches and convert to points (Word uses 72 per inch).
  const widthInput = document.getElementById("imageWidth") as HTMLInputElement | null;
  const widthText = widthInput?.value.trim() ?? "";
  let targetWidthPts: number | null = null;
  if (widthText !== "") {
    const inches = parseFloat(widthText);
    if (!(inches > 0)) {
      setStatus("Please enter a width greater than 0, like 3.5.");
      return;
    }
    targetWidthPts = inches * 72;
  }

  setStatus("Processing images...");
  try {
  // CHANGED: destructure the new return value and pass setStatus for progress text.
  const { imageMap, failed } = await buildImageMap(input.files, setStatus);
    if (imageMap.size === 0) {
      // CHANGED: mention failures if that's why nothing was usable.
      setStatus(failed.length
        ? `No images could be used. Failed: ${failed.join(", ")}`
        : "No images were found in that folder");
      return;
    }

    const host = Office.context.host;
    if (host === Office.HostType.Word) {
      await insertIntoWord(imageMap, targetWidthPts);
    } else if (host === Office.HostType.PowerPoint) {
      await insertIntoPowerPoint(imageMap);
    } else {
      setStatus("Auto Populate Images works in Word and PowerPoint.");
      return;
    }
      // CHANGED: report HEIC failures instead of always saying "Done"
    setStatus(failed.length
      ? `Done, but ${failed.length} HEIC file(s) couldn't be converted: ${failed.join(", ")}`
      : "Done");
  } catch (error) {
    console.error(error);
    setStatus("Could not populate images. Please try again.");
  }
}

/**
 * Binds the Populate Images button to the folder workflow.
 * There are no parameters.
 * Returns nothing.
 */
export function initImagesView(): void {
  const runButton = document.getElementById("run");
  if (runButton) {
    runButton.onclick = () => {
      void handlePopulateImages();
    };
  }
}
