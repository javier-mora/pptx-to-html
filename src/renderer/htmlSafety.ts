/** Escapes content placed in an HTML attribute. */
export function escapeAttribute(value: unknown): string {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/** PPTX colors are expected to be hex values. Reject arbitrary CSS from input XML. */
export function safeColor(value: unknown, fallback = "transparent"): string {
  const color = String(value ?? "").trim();
  return /^#[0-9a-f]{3,8}$/i.test(color) || /^(transparent|currentcolor)$/i.test(color)
    ? color
    : fallback;
}

/** Keeps font names usable while preventing an XML value from breaking a style attribute. */
export function safeFontFamily(value: unknown): string {
  const font = String(value ?? "").trim();
  return /^[\p{L}\p{N} ,._-]{1,100}$/u.test(font) ? font : "Arial";
}

const GENERIC_FAMILY = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i;
const SERIF_NAME = /times|georgia|garamond|cambria|palatino|constantia|book|roman|serif|caslon|baskerville/i;

/**
 * Builds a CSS font-family list from a PPTX typeface name.
 *
 * A bare `font-family: Georgia` gives the browser no instruction when that exact face is
 * missing, which is the common case outside Windows: it falls back to the default family,
 * the text measures differently, and lines wrap where the deck did not. Quoting the name
 * and appending a generic family of the same class keeps the substitute in the same
 * ballpark and the line count closer to the original.
 */
export function cssFontFamily(value: unknown): string {
  const raw = safeFontFamily(value);
  const parts = raw.split(",").map((p) => p.trim()).filter(Boolean);
  if (parts.length === 0) return "Arial, sans-serif";

  // safeFontFamily() already rejected quotes and other CSS syntax, so single-quoting is safe.
  const list = parts.map((p) => (GENERIC_FAMILY.test(p) || /^[\w-]+$/.test(p) ? p : `'${p}'`));
  if (!GENERIC_FAMILY.test(parts[parts.length - 1])) {
    list.push(SERIF_NAME.test(raw) ? "serif" : "sans-serif");
  }
  return list.join(", ");
}

export function imageMimeType(path: string): string {
  const ext = path.split(".").pop()?.toLowerCase();
  switch (ext) {
    case "jpg":
    case "jpeg": return "image/jpeg";
    case "gif": return "image/gif";
    case "svg": return "image/svg+xml";
    case "webp": return "image/webp";
    case "bmp": return "image/bmp";
    case "tif":
    case "tiff": return "image/tiff";
    default: return "image/png";
  }
}
