/* global Word */
import { insertTaggedControl } from "../shared/contentControl";
import type { ProjectField } from "./fields";

export async function insertFieldContentControl(field: ProjectField): Promise<void> {
  await insertTaggedControl(field.id, field.label, field.value.trim() || `[${field.label}]`);
}

/** Overwrites every content control whose tag matches a field id. Returns how many were updated. */
export async function updateDocumentFromFields(fields: ProjectField[]): Promise<number> {
  let updated = 0;
  await Word.run(async (context) => {
    const controls = context.document.contentControls;
    controls.load("items/tag");
    await context.sync();

    const byId = new Map(fields.map((f) => [f.id, f]));
    for (const control of controls.items) {
      const field = byId.get(control.tag);
      if (field) {
        control.insertText(field.value, Word.InsertLocation.replace);
        updated += 1;
      }
    }
    await context.sync();
  });
  return updated;
}
