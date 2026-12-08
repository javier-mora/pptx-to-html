import { TextElement } from "../models/SlideElement";
import { cssFontFamily, safeColor } from "./htmlSafety";

/**
 * Renders a text element as an absolutely positioned HTML <div>.
 * @param el Text element to render.
 * @returns HTML string representing the text element.
 */
export function renderTextElement(el: TextElement): string {
  const nf = (n: number, fb = 0) => (Number.isFinite(n) ? n : fb);
  const x = nf(el.position?.x, 0) / 9525;
  const y = nf(el.position?.y, 0) / 9525;
  const w = nf(el.size?.width, 0) / 9525;
  const h = nf(el.size?.height, 0) / 9525;
  const pad = el.padding || { left: 0, top: 0, right: 0, bottom: 0 };
  const textAlign = el.align?.horizontal || "left";
  const justify = el.align?.vertical === "middle" ? "center" : el.align?.vertical === "bottom" ? "flex-end" : "flex-start";
  const inner = el.html ? el.html : escape(el.content);
  const rotation = Number.isFinite(el.rotationDeg) && el.rotationDeg ? `transform:rotate(${el.rotationDeg}deg); transform-origin:center;` : "";
  // `overflow: visible` mirrors PowerPoint: a text box without autofit does not clip, it lets the
  // text spill past its frame. Clipping here silently swallows the bottom half of a title that
  // wrapped one line further than the author's machine did, which reads as a broken deck rather
  // than as a tight box. The slide wrapper still clips, so text cannot escape the slide.
  return `<div style="
    position: absolute;
    left: ${x}px;
    top: ${y}px;
    width: ${w}px;
    height: ${h}px;
    box-sizing: border-box;
    z-index: ${Number.isFinite(el.zIndex) ? el.zIndex : 0};
    display: flex;
    flex-direction: column;
    justify-content: ${justify};
    text-align: ${textAlign};
    padding: ${pad.top}px ${pad.right}px ${pad.bottom}px ${pad.left}px;
    font-family: ${cssFontFamily(el.font?.name)};
    font-size: ${nf(Number(el.font?.size), 12)}pt;
    font-weight: ${el.font?.weight || "normal"};
    color: ${safeColor(el.font?.color, "#000")};
    overflow: visible;
    white-space: pre-wrap;
    ${rotation}
  ">${inner}</div>`;
}

function escape(str: string): string {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
