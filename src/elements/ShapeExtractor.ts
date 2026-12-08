import { ShapeElement } from "../models/SlideElement";
import { XmlHelper } from "../core/XmlHelper";

/**
 * Responsible for extracting shape elements (including connectors) from a slide XML node.
 */
export class ShapeExtractor {
  /**
   * Extracts shape and connector elements from the <spTree> element of the slide.
   * @param spTree The <spTree> element.
   * @param themeColors Theme color mapping.
   * @returns List of ShapeElement extracted.
   */
  static extract(spTree: Element | null, themeColors: Record<string, string>): ShapeElement[] {
    if (!spTree) return [];

    const elements: ShapeElement[] = [];

    const allShapes = [
      ...Array.from(spTree.getElementsByTagNameNS("*", "sp")),
      ...Array.from(spTree.getElementsByTagNameNS("*", "cxnSp"))
    ];

    for (const shape of allShapes) {
      const transform = XmlHelper.getAbsoluteTransform(shape, spTree);
      const { x, y, cx, cy, rotationDeg } = transform;

      const prstGeom = shape.getElementsByTagNameNS("*", "prstGeom")[0];
      const shapeType = prstGeom?.getAttribute("prst") ?? "rect";

      const spPr = shape.getElementsByTagNameNS("*", "spPr")[0];
      let connectorPoints: ShapeElement["connectorPoints"];
      if (shape.localName === "cxnSp") {
        const adjustments: Record<string, number> = {};
        for (const guide of Array.from(prstGeom?.getElementsByTagNameNS("*", "gd") ?? [])) {
          const match = guide.getAttribute("fmla")?.match(/^val\s+(-?\d+)$/);
          if (match) adjustments[guide.getAttribute("name") || ""] = Number(match[1]) / 1000;
        }
        const a = adjustments.adj1 ?? 50;
        const b = adjustments.adj2 ?? 50;
        const c = adjustments.adj3 ?? 50;
        const vertices: Record<string, number[][]> = {
          straightConnector1: [[0, 0], [100, 100]],
          bentConnector2: [[0, 0], [100, 0], [100, 100]],
          bentConnector3: [[0, 0], [a, 0], [a, 100], [100, 100]],
          bentConnector4: [[0, 0], [a, 0], [a, b], [100, b], [100, 100]],
          bentConnector5: [[0, 0], [a, 0], [a, b], [c, b], [c, 100], [100, 100]],
        };
        const xfrm = spPr?.getElementsByTagNameNS("*", "xfrm")[0];
        const flipH = ["1", "true"].includes(xfrm?.getAttribute("flipH") || "");
        const flipV = ["1", "true"].includes(xfrm?.getAttribute("flipV") || "");
        connectorPoints = vertices[shapeType]?.map(([px, py]) => ({
          x: flipH ? 100 - px : px, y: flipV ? 100 - py : py,
        }));
      }

      let fillColor = "transparent";
      let borderColor = "transparent";
      let strokeWidth: number | undefined = undefined;
      let headEnd: { type?: string; w?: string; len?: string } | undefined = undefined;
      let tailEnd: { type?: string; w?: string; len?: string } | undefined = undefined;

      if (spPr) {
        const solidFill = spPr.getElementsByTagNameNS("*", "solidFill")[0] ?? null;
        fillColor = XmlHelper.getColorFromElement(solidFill, themeColors) ?? "transparent";

        const ln = spPr.getElementsByTagNameNS("*", "ln")[0];
        const borderFill = ln?.getElementsByTagNameNS("*", "solidFill")[0] ?? null;
        borderColor = XmlHelper.getColorFromElement(borderFill, themeColors) ?? "transparent";

        // Extract line width (w) in EMUs and convert to px if present
        const wAttr = ln?.getAttribute("w");
        if (wAttr) {
          const w = Number(wAttr);
          if (!isNaN(w)) {
            strokeWidth = w / 9525; // EMUs to px (approx at 96dpi)
          }
        }

        // Arrowheads: <a:headEnd> and <a:tailEnd> with attributes type, w, len
        const headEndEl = ln?.getElementsByTagNameNS("*", "headEnd")[0] ?? null;
        const tailEndEl = ln?.getElementsByTagNameNS("*", "tailEnd")[0] ?? null;

        headEnd = headEndEl
          ? {
              type: headEndEl.getAttribute("type") || undefined,
              w: headEndEl.getAttribute("w") || undefined,
              len: headEndEl.getAttribute("len") || undefined,
            }
          : undefined;

        tailEnd = tailEndEl
          ? {
              type: tailEndEl.getAttribute("type") || undefined,
              w: tailEndEl.getAttribute("w") || undefined,
              len: tailEndEl.getAttribute("len") || undefined,
            }
          : undefined;
      }

      if (fillColor === "transparent") {
        const style = shape.getElementsByTagNameNS("*", "style")[0];
        const fillRef = style?.getElementsByTagNameNS("*", "fillRef")[0];
        const schemeClr = fillRef?.getElementsByTagNameNS("*", "schemeClr")[0];
        const val = schemeClr?.getAttribute("val");
        if (val && themeColors[val]) {
          fillColor = themeColors[val];
        }
      }

      const element: ShapeElement = {
        type: "shape",
        zIndex: XmlHelper.getZIndex(shape, spTree),
        shapeType,
        connectorPoints,
        position: { x, y },
        size: { width: cx, height: cy },
        fillColor,
        borderColor,
        strokeWidth,
        rotationDeg,
        headEnd,
        tailEnd,
      };

      elements.push(element);
    }

    return elements;
  }
}
