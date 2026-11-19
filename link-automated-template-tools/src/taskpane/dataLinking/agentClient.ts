/* global fetch, encodeURIComponent */
/** Every call to the C# Project Links agent lives here. */
import type { OfficeLinksCatalog } from "./types";

export const AGENT_BASE_URL = "http://127.0.0.1:17834";
const NOT_RUNNING = "Watcher not running — start the Project Links agent";

type Reply = { ok: boolean; error?: string };

async function agent<T extends Reply>(path: string, body?: unknown): Promise<T> {
  try {
    const res = await fetch(
      `${AGENT_BASE_URL}${path}`,
      body === undefined
        ? undefined
        : { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) }
    );
    const json = (await res.json()) as T;
    if (!res.ok && json.ok !== false) {
      return { ok: false, error: `HTTP ${res.status}` } as T;
    }
    return json;
  } catch {
    return { ok: false, error: NOT_RUNNING } as T;
  }
}

const q = (folder: string) => `?folder=${encodeURIComponent(folder)}`;

export const agentHealth = () => agent<Reply & { watching?: string[] }>("/health");
export const agentWatchFolder = (folder: string) => agent<Reply>("/watch", { folder });
export const agentSaveCatalog = (folder: string, catalog: OfficeLinksCatalog) =>
  agent<Reply>("/catalog", { folder, catalog });
export const agentGetCatalog = (folder: string) =>
  agent<Reply & { exists?: boolean; catalog?: OfficeLinksCatalog }>(`/catalog${q(folder)}`);
export const agentGetValues = (folder: string) =>
  agent<Reply & { values?: Record<string, string>; errors?: string[] }>(`/values${q(folder)}`);
