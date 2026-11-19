/* global Office, console, document */
import { byId, makeButton, setStatus } from "../shared/dom";
import { ensureUnique, slugify } from "../shared/text";
import { onViewShown } from "../navigation";
import { loadProjectFields, saveProjectFields } from "./fields";
import type { ProjectField } from "./fields";
import { insertFieldContentControl, updateDocumentFromFields } from "./wordFields";

let fields: ProjectField[] = [];

const say = (message: string): void => setStatus("project-status", message);
const inWord = (): boolean => Office.context.host === Office.HostType.Word;

function textInput(id: string, value: string, placeholder: string, onInput: (v: string) => void): HTMLElement[] {
  const label = document.createElement("label");
  label.htmlFor = id;
  label.textContent = placeholder ? "Value" : "Field name";
  const input = document.createElement("input");
  input.type = "text";
  input.id = id;
  input.value = value;
  input.placeholder = placeholder;
  input.oninput = () => {
    onInput(input.value);
    saveProjectFields(fields); // the id stays stable so existing content controls still match
  };
  return [label, input];
}

function renderField(field: ProjectField, index: number): HTMLElement {
  const card = document.createElement("div");
  card.className = "field-card";

  const actions = document.createElement("div");
  actions.className = "field-actions";
  actions.append(
    makeButton("Insert into document", "insert-btn", () => void handleInsert(field)),
    makeButton("Remove", "remove-btn", () => {
      fields = fields.filter((f) => f.id !== field.id);
      persistAndRender("Field removed.");
    })
  );

  card.append(
    ...textInput(`field-label-${index}`, field.label, "", (v) => (field.label = v)),
    ...textInput(`field-value-${index}`, field.value, "Enter value for this project", (v) => (field.value = v)),
    actions
  );
  return card;
}

function renderFields(): void {
  const list = byId("field-list");
  if (!list) return;
  list.innerHTML = "";
  fields.forEach((field, i) => list.appendChild(renderField(field, i)));
}

function persistAndRender(message?: string): void {
  saveProjectFields(fields);
  renderFields();
  if (message) say(message);
}

async function handleInsert(field: ProjectField): Promise<void> {
  if (!inWord()) return say("Insert into document is available in Word. Open a Word template to place fields.");
  try {
    await insertFieldContentControl(field);
    say(`Inserted “${field.label}” at the cursor.`);
  } catch (error) {
    console.error(error);
    say("Could not insert field. Place the cursor in the document and try again.");
  }
}

async function handleUpdate(): Promise<void> {
  if (!inWord()) return say("Update Documents works in Word for this version. Open a Word template and try again.");
  saveProjectFields(fields);
  try {
    const count = await updateDocumentFromFields(fields);
    say(
      count === 0
        ? "No matching fields found in this document. Use Insert into document first (or open a prepared template)."
        : `Updated ${count} field${count === 1 ? "" : "s"} in this document.`
    );
  } catch (error) {
    console.error(error);
    say("Could not update this document. Please try again.");
  }
}

export function initProjectDataView(): void {
  fields = loadProjectFields();
  onViewShown("project", renderFields);

  const add = byId("add-field");
  if (add) {
    add.onclick = () => {
      const label = "New Field";
      fields.push({ id: ensureUnique(slugify(label), fields.map((f) => f.id)), label, value: "" });
      persistAndRender("Field added.");
    };
  }
  const update = byId("update-documents");
  if (update) update.onclick = () => void handleUpdate();
}
