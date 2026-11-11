/* global Word */

/**
 * Replaces placeholder text in the open Word document with matching images.
 * `imageMap` keys are placeholder names (filename without extension); values are base64 images.
 * Returns a promise that resolves after Word applies the replacements.
 */
// NEW: width in points; null = fit the placeholder box
export async function insertIntoWord(imageMap: Map<string, string>, targetWidthPts: number | null): Promise<void> {
  await Word.run(async (context) => {
    const lookup = new Map<string, string>();
    for (const [name, base64] of imageMap.entries()) {
      lookup.set(name.trim().toLowerCase(), base64);
    }
    // NEW: load every inline picture in the body with its alt text and size.
    const pictures = context.document.body.inlinePictures;
    pictures.load("items/altTextTitle,items/altTextDescription,items/width,items/height");
    await context.sync();

    // NEW: replace each placeholder whose alt text matches a filename.
    const replaced: { newPic: Word.InlinePicture; boxW: number; boxH: number }[] = [];

    for (const pic of pictures.items) {
      const candidates = [pic.altTextDescription, pic.altTextTitle].map((s) =>
        (s || "").trim().toLowerCase()
      );
      const key = candidates.find((k) => k && lookup.has(k));
      if (!key) {
        continue; // Not a placeholder we have an image for.
      }

      const newPic = pic
        .getRange()
        .insertInlinePictureFromBase64(lookup.get(key)!, Word.InsertLocation.replace);

      // Keep the alt text so the template can be populated again later.
      newPic.altTextDescription = pic.altTextDescription;
      newPic.altTextTitle = pic.altTextTitle;

      newPic.load("width,height");
      replaced.push({ newPic, boxW: pic.width, boxH: pic.height });
    }
    await context.sync();

    // NEW: scale each image to fit inside its placeholder box without stretching.
    for (const { newPic, boxW, boxH } of replaced) {
      // CHANGED: use the typed width if there is one, otherwise fit the placeholder box.
      const scale = targetWidthPts
    ? targetWidthPts / newPic.width
    : Math.min(boxW / newPic.width, boxH / newPic.height);
      newPic.lockAspectRatio = true;
      newPic.width = newPic.width * scale;
      newPic.height = newPic.height * scale;
    }
    await context.sync();

    const textPics: Word.InlinePicture[] = [];
    for (const [filename, base64Image] of imageMap.entries()) {
      const searchResults = context.document.body.search(filename, { matchCase: false });
      searchResults.load("items");
      await context.sync();

      for (const range of searchResults.items) {
        const pic = range.insertInlinePictureFromBase64(base64Image, Word.InsertLocation.replace);
        pic.load("width,height");
        textPics.push(pic);
      }
    }
    await context.sync();

    if (targetWidthPts) {
      for (const pic of textPics) {
        const scale = targetWidthPts / pic.width;
        pic.lockAspectRatio = true;
        pic.width = pic.width * scale;
        pic.height = pic.height * scale;
      }
      await context.sync();
    }
  });
}
