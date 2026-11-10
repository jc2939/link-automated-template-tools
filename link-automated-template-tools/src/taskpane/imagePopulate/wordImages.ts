/* global Word */

/**
 * Replaces placeholder text in the open Word document with matching images.
 * `imageMap` keys are placeholder names (filename without extension); values are base64 images.
 * Returns a promise that resolves after Word applies the replacements.
 */
export async function insertIntoWord(imageMap: Map<string, string>): Promise<void> {
  await Word.run(async (context) => {
    for (const [filename, base64Image] of imageMap.entries()) {
      const searchResults = context.document.body.search(filename, { matchCase: false });
      searchResults.load("items");
      await context.sync();

      for (const range of searchResults.items) {
        range.insertInlinePictureFromBase64(base64Image, Word.InsertLocation.replace);
      }
    }
    await context.sync();
  });
}
