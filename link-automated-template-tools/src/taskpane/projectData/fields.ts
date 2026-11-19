/* global localStorage */
import { slugify } from "../shared/text";

export interface ProjectField {
  id: string;
  label: string;
  value: string;
}

const STORAGE_KEY = "office-addin-project-data-v1";

const DEFAULT_FIELDS: ProjectField[] = [
  { id: "project_name", label: "Project Name", value: "" },
  { id: "client_address", label: "Client Address", value: "" },
  { id: "inspection_date", label: "Inspection Date", value: "" },
  { id: "scope", label: "Scope", value: "" },
  { id: "inspection_notes", label: "Inspection Notes", value: "" },
];

const defaults = (): ProjectField[] => DEFAULT_FIELDS.map((f) => ({ ...f }));

export function loadProjectFields(): ProjectField[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    const parsed = raw ? (JSON.parse(raw) as ProjectField[]) : null;
    if (!Array.isArray(parsed) || parsed.length === 0) {
      return defaults();
    }
    return parsed.map((f) => ({
      id: f.id || slugify(f.label || "field"),
      label: f.label || f.id || "Field",
      value: f.value ?? "",
    }));
  } catch {
    return defaults();
  }
}

export function saveProjectFields(fields: ProjectField[]): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(fields));
}
