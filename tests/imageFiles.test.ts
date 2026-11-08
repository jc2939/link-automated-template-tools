import { imageKeyFromFileName } from "../link-automated-template-tools/src/taskpane/imagePopulate/imageFiles";

describe("imageKeyFromFileName", () => {
  it("strips a normal file extension", () => {
    expect(imageKeyFromFileName("SitePhoto.png")).toBe("SitePhoto");
  });

  it("keeps only the name before the last dot", () => {
    expect(imageKeyFromFileName("archive.tar.gz")).toBe("archive.tar");
  });

  it("returns the original name when there is no extension", () => {
    expect(imageKeyFromFileName("Logo")).toBe("Logo");
  });

  it("returns the original name for a leading-dot filename", () => {
    expect(imageKeyFromFileName(".gitignore")).toBe(".gitignore");
  });
});
