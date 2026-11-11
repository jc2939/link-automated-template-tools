import heic2any from "heic2any";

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

/** Returns true for HEIC/HEIF files. Browsers often leave file.type empty for .heic, so the extension is checked too. */
export function isHeic(file: File): boolean {
  const name = file.name.toLowerCase();
  return (
    file.type === "image/heic" ||
    file.type === "image/heif" ||
    name.endsWith(".heic") ||
    name.endsWith(".heif")
  );
}

/** Converts a HEIC file to a JPEG Blob in the browser. */
export async function convertHeicToJpeg(file: File): Promise<Blob> {
  const result = await heic2any({ blob: file, toType: "image/jpeg", quality: 0.9 });
  return Array.isArray(result) ? result[0] : result;
}


/**
 * Reads an image file as base64 without the data-URL prefix.
 * `file` is one image from the selected folder.
 * Returns a promise that resolves to the base64 payload Office insert APIs expect.
 */
// CHANGED: parameter is now Blob
export function readFileAsBase64(file: Blob): Promise<string> {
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
 * Collects image files into a name-to-base64 map, converting HEIC files to JPEG first.
 * `files` is the folder picker's file list.
 * `onProgress` is an optional callback that receives status text while HEIC files convert.
 * Returns the map (keyed by filename without extension) and the names of files that failed to convert.
 */
export async function buildImageMap(
  files: FileList,
  onProgress?: (message: string) => void
): Promise<{ imageMap: Map<string, string>; failed: string[] }> {
  const imageMap = new Map<string, string>();
  const failed: string[] = [];

  for (let index = 0; index < files.length; index += 1) {
    const file = files[index];
    let blob: Blob;
    //CHANGED: Combined the if checks into one chain for readability
    if (isHeic(file)) {
      onProgress?.(`Converting ${file.name}...`);
      try {
        blob = await convertHeicToJpeg(file);
      } catch (error) {
        console.error(`HEIC conversion failed for ${file.name}`, error);
        failed.push(file.name);
        continue;
      }
    } else if (file.type.startsWith("image/")) {
      blob = file;
    } else {
      continue; // not an image
    }
    // The key is the ORIGINAL name, so IMG_1234.heic still matches "IMG_1234".
    imageMap.set(imageKeyFromFileName(file.name), await readFileAsBase64(blob));
  }
  return { imageMap, failed };
}