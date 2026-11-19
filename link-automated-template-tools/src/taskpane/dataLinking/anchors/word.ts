/* global Word */
import { insertTaggedControl } from "../../shared/contentControl";
import { samePath } from "../../shared/text";
import type { DataAnchor, DataLink, OfficeLinksCatalog } from "../types";

export const createWordAnchor = (label: string, anchorId: string): Promise<void> =>
  insertTaggedControl(anchorId, label);

export const insertLinkedContentControl = (link: DataLink, anchor: DataAnchor, displayValue?: string): Promise<void> =>
  insertTaggedControl(link.targetTag, anchor.label, (displayValue ?? "").trim() || `[${anchor.label}]`);

export async function refreshOpenWordDocument(
  catalog: OfficeLinksCatalog,
  targetRelPath: string,
  valuesByAnchorId: Map<string, string>
): Promise<number> {
  const links = catalog.links.filter((l) => samePath(l.targetRelPath, targetRelPath));
  if (links.length === 0) {
    return 0;
  }
  const byTag = new Map(links.map((l) => [l.targetTag, l]));

  let updated = 0;
  await Word.run(async (context) => {
    const controls = context.document.contentControls;
    controls.load("items/tag");
    await context.sync();

    for (const control of controls.items) {
      const link = byTag.get(control.tag);
      const value = link ? valuesByAnchorId.get(link.anchorId) : undefined;
      if (value !== undefined) {
        control.insertText(value, Word.InsertLocation.replace);
        updated += 1;
      }
    }
    await context.sync();
  });
  return updated;
}
