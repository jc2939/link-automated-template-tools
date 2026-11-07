/* global console, Office */

/**
 * Inserts one image at the current PowerPoint selection.
 * `base64Image` is the raw base64 payload, without a data-URL prefix.
 * Returns a promise that resolves when Office finishes the insert.
 */
function insertImageAtSelection(base64Image: string): Promise<void> {
  return new Promise((resolve) => {
    Office.context.document.setSelectedDataAsync(
      base64Image,
      { coercionType: Office.CoercionType.Image },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.error(result.error.message);
        }
        resolve();
      }
    );
  });
}

/**
 * Inserts each image at the current PowerPoint selection.
 * `imageMap` values are base64 images. Keys are unused; PowerPoint has no filename search here.
 * Returns a promise that resolves after every image has been sent to the selection.
 */
export async function insertIntoPowerPoint(imageMap: Map<string, string>): Promise<void> {
  for (const [, base64Image] of imageMap.entries()) {
    await insertImageAtSelection(base64Image);
  }
}
