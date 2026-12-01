/** Screen ids for the task pane. */
export type ViewId = "home" | "images" | "project" | "linking";

const viewElementIds: Record<ViewId, string> = {
  home: "view-home",
  images: "view-images",
  project: "view-project",
  linking: "view-linking",
};

const shownHandlers: Partial<Record<ViewId, () => void>> = {};

/** Run `handler` every time `view` becomes visible (the old showView did this inline). */
export function onViewShown(view: ViewId, handler: () => void): void {
  shownHandlers[view] = handler;
}

/**
 * Checks whether a string is a known screen id.
 * `value` comes from a button's `data-nav` attribute (or null if missing).
 * Returns true when the value is a registered ViewId.
 */
export function isViewId(value: string | null): value is ViewId {
  return value !== null && value in viewElementIds;
}

/**
 * Shows one task-pane screen and hides the others.
 * `view` is the screen to show (home or a feature view).
 * Returns nothing.
 */
export function showView(view: ViewId): void {
  (Object.keys(viewElementIds) as ViewId[]).forEach((key) => {
    document.getElementById(viewElementIds[key])?.classList.toggle("hidden", key !== view);
  });
  shownHandlers[view]?.();
}

/**
 * Wires every button that has a `data-nav` attribute to switch screens.
 * There are no parameters; home and back buttons declare their target in HTML.
 * Returns nothing.
 */
export function initNavigation(): void {
  document.querySelectorAll<HTMLButtonElement>("[data-nav]").forEach((button) => {
    button.onclick = () => {
      const target = button.getAttribute("data-nav");
      if (isViewId(target)) {
        showView(target);
      }
    };
  });
}
