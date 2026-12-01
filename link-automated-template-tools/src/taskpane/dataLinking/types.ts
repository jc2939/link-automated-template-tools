export type SourceKind = "xlsx" | "docx" | "pptx";

export interface DataAnchor {
  id: string;
  label: string;
  sourceRelPath: string;
  sourceKind: SourceKind;
  /** Named range (xlsx), content-control tag (docx), or shape name (pptx). */
  anchorId: string;
}

export interface DataLink {
  id: string;
  /** References DataAnchor.id */
  anchorId: string;
  targetRelPath: string;
  /** Content-control tag (or shape name) in the destination file. */
  targetTag: string;
}

export interface OfficeLinksCatalog {
  version: 1;
  anchors: DataAnchor[];
  links: DataLink[];
}

export interface DataLinkingSession {
  folderName: string;
  catalog: OfficeLinksCatalog;
  /** Relative path of the currently open document within the project, if known. */
  currentDocRelPath: string;
  /** Absolute project folder path used by the C# watcher. */
  projectFolderPath: string;
}
