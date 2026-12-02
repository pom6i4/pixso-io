import {
  convertMetafileToDataUrl,
  convertMetafileToSvgDataUrl as emfToSvgDataUrl,
} from "emf-converter";

/**
 * Converts a raw EMF, EMF+, or WMF ArrayBuffer into a vector SVG data URL
 * (falling back to PNG data URL if SVG conversion returns null).
 */
export async function convertMetafileToSvgDataUrl(
  buffer: ArrayBuffer,
  format: "emf" | "wmf"
): Promise<string | null> {
  try {
    const svgUrl = await emfToSvgDataUrl(buffer);
    if (svgUrl) return svgUrl;
    return await convertMetafileToDataUrl(buffer);
  } catch (err) {
    console.error(`[emf-parser] Failed to convert ${format.toUpperCase()}:`, err);
    return null;
  }
}
