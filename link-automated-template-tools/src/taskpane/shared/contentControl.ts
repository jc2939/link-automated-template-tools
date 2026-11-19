/* global Word */

/**
 * Wraps the current Word selection in a tagged content control.
 * Replaces three near-identical copies (createWordAnchor, insertLinkedContentControl,
 * insertFieldContentControl). Pass `text` to set the visible value.
 */
export async function insertTaggedControl(tag: string, title: string, text?: string): Promise<void> {
  await Word.run(async (context) => {
    const control = context.document.getSelection().insertContentControl();
    control.tag = tag;
    control.title = title;
    control.appearance = Word.ContentControlAppearance.boundingBox;
    control.placeholderText = title;
    if (text !== undefined) {
      control.insertText(text, Word.InsertLocation.replace);
    }
    await context.sync();
  });
}
