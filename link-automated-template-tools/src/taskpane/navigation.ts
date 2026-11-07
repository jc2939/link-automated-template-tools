/** Screen ids for the task pane. */
export type ViewId = "home" | "images";

const viewElementIds: Record<ViewId, string> = {
  home: "view-home",
  images: "view-images",
};

/**
 * Shows one task-pane screen and hides the others.
 * `view` is the screen to show: home or the images tool.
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
 * Wires the feature button and the back button.
 * There are no parameters; the buttons are already in the page.
 * Returns nothing.
 */
export function initNavigation(): void {
  const navImages = document.getElementById("nav-images");
  if (navImages) {
    navImages.onclick = () => showView("images");
  }

  document.querySelectorAll<HTMLButtonElement>(".back-btn[data-nav]").forEach((button) => {
    button.onclick = () => {
      const target = button.getAttribute("data-nav");
      showView(target === "images" ? "images" : "home");
    };
  });
}
