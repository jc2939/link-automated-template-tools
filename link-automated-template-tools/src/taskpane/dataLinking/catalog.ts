/* global localStorage */
import type { DataLinkingSession, OfficeLinksCatalog, SourceKind } from "./types";

export const CATALOG_FILENAME = ".office-links.json";
const STORAGE_KEY = "office-addin-data-linking-v1";

export const emptyCatalog = (): OfficeLinksCatalog => ({ version: 1, anchors: [], links: [] });

export function parseCatalog(raw: string): OfficeLinksCatalog {
  const parsed = JSON.parse(raw) as Partial<OfficeLinksCatalog>;
  return {
    version: 1,
    anchors: Array.isArray(parsed.anchors) ? parsed.anchors : [],
    links: Array.isArray(parsed.links) ? parsed.links : [],
  };
}

export const stringifyCatalog = (catalog: OfficeLinksCatalog): string => `${JSON.stringify(catalog, null, 2)}\n`;

export function sourceKindFromPath(relPath: string): SourceKind | null {
  const lower = relPath.toLowerCase();
  if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) return "xlsx";
  if (lower.endsWith(".docx")) return "docx";
  if (lower.endsWith(".pptx")) return "pptx";
  return null;
}

export function loadSession(): DataLinkingSession | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    const parsed = raw ? (JSON.parse(raw) as DataLinkingSession) : null;
    if (!parsed?.catalog) return null;
    return {
      folderName: parsed.folderName || "",
      catalog: parseCatalog(JSON.stringify(parsed.catalog)),
      currentDocRelPath: parsed.currentDocRelPath || "",
      projectFolderPath: parsed.projectFolderPath || "",
    };
  } catch {
    return null;
  }
}

export function saveSession(session: DataLinkingSession): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(session));
}

export function guessRelPathFromUrl(url: string | undefined): string {
  if (!url) return "";
  try {
    const parts = decodeURIComponent(url).replace(/\\/g, "/").split("/");
    return parts[parts.length - 1] || "";
  } catch {
    return "";
  }
}

/** Parent folder of a local document URL, e.g. file:///C:/Jobs/Acme/Report.docx → C:\Jobs\Acme */
export function guessProjectFolderFromUrl(url: string | undefined): string {
  if (!url) return "";
  try {
    let decoded = decodeURIComponent(url).replace(/^file:\/\//i, "");
    if (/^\/[A-Za-z]:/.test(decoded)) decoded = decoded.slice(1);
    const normalized = decoded.replace(/\//g, "\\");
    if (!/^[A-Za-z]:\\/.test(normalized)) return "";
    const idx = normalized.lastIndexOf("\\");
    return idx > 2 ? normalized.slice(0, idx) : "";
  } catch {
    return "";
  }
}

export const makeTargetTag = (linkId: string): string => `dlink_${linkId}`;

export const makeLinkId = (): string =>
  `lnk_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
