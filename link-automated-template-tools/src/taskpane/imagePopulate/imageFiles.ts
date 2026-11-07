/**
 * Drops the file extension so the name can match placeholder text.
 * `fileName` is the image name, such as `SitePhoto.png`.
 * Returns the name without its extension, or the original name when it has no dot.
 */
export function imageKeyFromFileName(fileName: string): string {
  const dot = fileName.lastIndexOf(".");
  if (dot <= 0) {
    return fileName;
  }
  return fileName.substring(0, dot);
}

/**
 * Reads an image file as base64 without the data-URL prefix.
 * `file` is one image from the selected folder.
 * Returns a promise that resolves to the base64 payload Office insert APIs expect.
 */
export function readFileAsBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result;
      if (typeof result !== "string") {
        reject(new Error("Image could not be read as base64."));
        return;
      }
      resolve(result.split(",")[1] || "");
    };
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}

/**
 * Collects image files into a name-to-base64 map.
 * `files` is the folder picker's file list.
 * Returns a map keyed by filename without extension.
 */
export async function buildImageMap(files: FileList): Promise<Map<string, string>> {
  const imageMap = new Map<string, string>();
  for (let index = 0; index < files.length; index += 1) {
    const file = files[index];
    if (!file.type.startsWith("image/")) {
      continue;
    }
    const base64Data = await readFileAsBase64(file);
    imageMap.set(imageKeyFromFileName(file.name), base64Data);
  }
  return imageMap;
}
