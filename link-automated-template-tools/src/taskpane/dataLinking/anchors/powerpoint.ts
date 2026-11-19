/* global PowerPoint */
import { samePath } from "../../shared/text";
import type { DataAnchor, DataLink, OfficeLinksCatalog } from "../types";

/** PowerPoint has no content controls, so a shape's NAME is the id (visible in the Selection Pane). */
async function selectedShape(context: PowerPoint.RequestContext): Promise<PowerPoint.Shape> {
  const shapes = context.presentation.getSelectedShapes();
  shapes.load("items");
  await context.sync();
  if (shapes.items.length !== 1) {
    throw new Error("Select exactly one text box or shape first.");
  }
  return shapes.items[0];
}

export async function createPowerPointAnchor(anchorId: string): Promise<void> {
  await PowerPoint.run(async (context) => {
    (await selectedShape(context)).name = anchorId;
    await context.sync();
  });
}

/** Turns the selected shape into a link destination named with the link's tag. */
export async function insertLinkedShape(link: DataLink, anchor: DataAnchor, displayValue?: string): Promise<void> {
  await PowerPoint.run(async (context) => {
    const shape = await selectedShape(context);
    shape.name = link.targetTag;
    shape.textFrame.textRange.text = (displayValue ?? "").trim() || `[${anchor.label}]`;
    await context.sync();
  });
}

export async function refreshOpenPresentation(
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
  await PowerPoint.run(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items");
    await context.sync();
    slides.items.forEach((slide) => slide.shapes.load("items/name"));
    await context.sync();

    for (const slide of slides.items) {
      for (const shape of slide.shapes.items) {
        const link = byTag.get(shape.name);
        const value = link ? valuesByAnchorId.get(link.anchorId) : undefined;
        if (value !== undefined) {
          shape.textFrame.textRange.text = value;
          updated += 1;
        }
      }
    }
    await context.sync();
  });
  return updated;
}
