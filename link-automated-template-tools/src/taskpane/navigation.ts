/** Screen ids for the task pane. */
export type ViewId = "home" | "images";

const viewElementIds: Record<ViewId, string> = {
  home: "view-home",
  images: "view-images",
};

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
    const element = document.getElementById(viewElementIds[key]);
    if (!element) {
      return;
    }
    element.classList.toggle("hidden", key !== view);
  });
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
