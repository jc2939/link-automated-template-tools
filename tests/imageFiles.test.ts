import heic2any from "heic2any";
import { buildImageMap,
  convertHeicToJpeg,
  imageKeyFromFileName,
  isHeic, } from "../link-automated-template-tools/src/taskpane/imagePopulate/imageFiles";

jest.mock("heic2any", () => ({
  __esModule: true,
  default: jest.fn(),
}));
const mockHeic2any = heic2any as unknown as jest.Mock;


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

describe("isHeic", () => {
  it("detects by MIME type", () => {
    expect(isHeic(new File([""], "a.bin", { type: "image/heic" }))).toBe(true);
    expect(isHeic(new File([""], "a.bin", { type: "image/heif" }))).toBe(true);
  });

  it("detects by extension when the MIME type is empty", () => {
    expect(isHeic(new File([""], "IMG_1.HEIC", { type: "" }))).toBe(true);
    expect(isHeic(new File([""], "IMG_1.heif", { type: "" }))).toBe(true);
  });

  it("returns false for other images", () => {
    expect(isHeic(new File([""], "a.jpg", { type: "image/jpeg" }))).toBe(false);
  });
});

describe("convertHeicToJpeg", () => {
  const file = new File(["x"], "a.heic");

  it("returns the blob for a single result", async () => {
    const blob = new Blob(["jpeg"]);
    mockHeic2any.mockResolvedValue(blob);
    expect(await convertHeicToJpeg(file)).toBe(blob);
  });

  it("returns the first blob for an array result", async () => {
    const first = new Blob(["1"]);
    mockHeic2any.mockResolvedValue([first, new Blob(["2"])]);
    expect(await convertHeicToJpeg(file)).toBe(first);
  });
});

describe("buildImageMap", () => {
  // Builds a minimal FileList stand-in from an array of files.
  const toFileList = (files: File[]) =>
    Object.assign([...files], { item: (i: number) => files[i] }) as unknown as FileList;

  it("records failed HEIC conversions and keeps going", async () => {
  // Hide the expected console.error so the test output stays readable.
  const errorSpy = jest.spyOn(console, "error").mockImplementation(() => {});

  mockHeic2any.mockRejectedValue(new Error("bad"));
  const bad = new File(["x"], "bad.heic", { type: "" });

  const { imageMap, failed } = await buildImageMap(toFileList([bad]));

  expect(imageMap.size).toBe(0);
  expect(failed).toEqual(["bad.heic"]);
  expect(errorSpy).toHaveBeenCalled(); // also confirms the error was logged

  errorSpy.mockRestore();
});

  it("skips files that are not images", async () => {
    const text = new File(["hello"], "notes.txt", { type: "text/plain" });

    const { imageMap, failed } = await buildImageMap(toFileList([text]));

    expect(imageMap.size).toBe(0);
    expect(failed).toEqual([]);
  });

  it("reports progress while converting HEIC files", async () => {
    mockHeic2any.mockResolvedValue(new Blob(["jpeg"]));
    const heic = new File(["x"], "IMG_1.heic", { type: "" });
    const onProgress = jest.fn();

    const { imageMap } = await buildImageMap(toFileList([heic]), onProgress);

    expect(onProgress).toHaveBeenCalledWith("Converting IMG_1.heic...");
    expect(imageMap.has("IMG_1")).toBe(true);
  });
});
