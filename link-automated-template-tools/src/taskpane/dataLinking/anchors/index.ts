/* global Office */
/**
 * Host dispatch. The old file repeated `host === Word ? ... : ...` in four places;
 * those branches now live here, so callers never check the host themselves.
 */
import type { DataAnchor, DataLink, OfficeLinksCatalog, SourceKind } from "../types";
import { createExcelAnchor } from "./excel";
import { createPowerPointAnchor, insertLinkedShape, refreshOpenPresentation } from "./powerpoint";
import { createWordAnchor, insertLinkedContentControl, refreshOpenWordDocument } from "./word";

/** Word and PowerPoint can hold links; Excel only holds anchors. */
export function isLinkHost(host: Office.HostType): boolean {
  return host === Office.HostType.Word || host === Office.HostType.PowerPoint;
}

export function linkFileExtension(): ".docx" | ".pptx" {
  return Office.context.host === Office.HostType.Word ? ".docx" : ".pptx";
}

/** Returns a user-facing problem if the open host can't create an anchor for this file kind, else null. */
export function anchorHostProblem(kind: SourceKind): string | null {
  const host = Office.context.host;
  if (kind === "xlsx" && host !== Office.HostType.Excel) {
    return "Open this workbook in Excel to create the named range.";
  }
  if (kind === "docx" && host !== Office.HostType.Word) {
    return "Open this document in Word to create the content-control anchor.";
  }
  if (kind === "pptx" && host !== Office.HostType.PowerPoint) {
    return "Open this presentation in PowerPoint to create the shape anchor.";
  }
  return null;
}

export async function createAnchor(kind: SourceKind, label: string, anchorKey: string): Promise<void> {
  if (kind === "xlsx") {
    await createExcelAnchor(anchorKey);
  } else if (kind === "docx") {
    await createWordAnchor(label, anchorKey);
  } else {
    await createPowerPointAnchor(anchorKey);
  }
}

export async function insertLink(link: DataLink, anchor: DataAnchor, displayValue?: string): Promise<void> {
  if (Office.context.host === Office.HostType.Word) {
    await insertLinkedContentControl(link, anchor, displayValue);
  } else {
    await insertLinkedShape(link, anchor, displayValue);
  }
}

export function refreshOpenDocument(
  catalog: OfficeLinksCatalog,
  targetRelPath: string,
  values: Map<string, string>
): Promise<number> {
  return Office.context.host === Office.HostType.Word
    ? refreshOpenWordDocument(catalog, targetRelPath, values)
    : refreshOpenPresentation(catalog, targetRelPath, values);
}
