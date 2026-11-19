import { initNavigation, isViewId, showView } from "../link-automated-template-tools/src/taskpane/navigation";

describe("isViewId", () => {
  it("accepts registered view ids", () => {
    expect(isViewId("home")).toBe(true);
    expect(isViewId("images")).toBe(true);
    expect(isViewId("project")).toBe(true);
    expect(isViewId("linking")).toBe(true);

  });

  it("rejects unknown or missing values", () => {
    expect(isViewId("view that doesn't exist")).toBe(false);
    expect(isViewId("")).toBe(false);
    expect(isViewId(null)).toBe(false);
  });
});

describe("showView", () => {
  beforeEach(() => {
    document.body.innerHTML = `
      <section id="view-home"></section>
      <section id="view-images" class="hidden"></section>
    `;
  });

  it("shows the requested view and hides the others", () => {
    showView("images");

    expect(document.getElementById("view-home")?.classList.contains("hidden")).toBe(true);
    expect(document.getElementById("view-images")?.classList.contains("hidden")).toBe(false);
  });

  it("can switch back to home", () => {
    showView("images");
    showView("home");

    expect(document.getElementById("view-home")?.classList.contains("hidden")).toBe(false);
    expect(document.getElementById("view-images")?.classList.contains("hidden")).toBe(true);
  });
});

describe("initNavigation", () => {
  beforeEach(() => {
    document.body.innerHTML = `
      <section id="view-home"></section>
      <section id="view-images" class="hidden"></section>
      <button type="button" data-nav="images">Images</button>
      <button type="button" data-nav="home">Home</button>
      <button type="button" data-nav="nope">Invalid</button>
    `;
    initNavigation();
  });

  it("navigates when a valid data-nav button is clicked", () => {
    document.querySelector<HTMLButtonElement>('[data-nav="images"]')?.click();

    expect(document.getElementById("view-images")?.classList.contains("hidden")).toBe(false);
    expect(document.getElementById("view-home")?.classList.contains("hidden")).toBe(true);
  });

  it("ignores unknown data-nav values", () => {
    document.querySelector<HTMLButtonElement>('[data-nav="images"]')?.click();
    document.querySelector<HTMLButtonElement>('[data-nav="nope"]')?.click();

    expect(document.getElementById("view-images")?.classList.contains("hidden")).toBe(false);
  });
});
