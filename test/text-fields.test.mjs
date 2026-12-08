import assert from "node:assert/strict";
import test from "node:test";
import { rolldown } from "rolldown";

const bundle = await rolldown({ input: "src/elements/TextExtractor.ts" });
let TextExtractor;
try {
  const { output } = await bundle.generate({ format: "esm" });
  ({ TextExtractor } = await import(
    `data:text/javascript;base64,${Buffer.from(output[0].code).toString("base64")}`
  ));
} finally {
  await bundle.close();
}

// Minimal DOM surface for text extraction without a browser global Element.
function element(localName, children = [], textContent = "", attributes = {}) {
  const node = {
    localName, children, childNodes: children, nodeType: 1, textContent,
    parentElement: null,
    getAttribute: (name) => attributes[name] ?? null,
    getElementsByTagNameNS(namespace, name) {
      return children.flatMap((child) => [
        ...(child.localName === name ? [child] : []),
        ...child.getElementsByTagNameNS(namespace, name),
      ]);
    },
    querySelector(selector) {
      return this.getElementsByTagNameNS("*", selector.split("*|").at(-1))[0] ?? null;
    },
  };
  for (const child of children) child.parentElement = node;
  return node;
}

const text = (value) => element("t", [], value);
const run = (value) => element("r", [text(value)]);
const field = (value, type) => element("fld", [text(value)], "", { type });
const paragraph = (...children) => element("p", children);
function extract(...paragraphs) {
  return TextExtractor.extract(element("spTree", [
    element("sp", [element("txBody", paragraphs)]),
  ]), {});
}

test("conserva cuadros que solo contienen un número de diapositiva o una fecha", () => {
  for (const [value, type] of [["7", "slidenum"], ["08/12/2026", "datetime1"]]) {
    const elements = extract(paragraph(field(value, type)));
    assert.equal(elements.length, 1);
    assert.equal(elements[0].content, value);
  }
});

test("conserva el orden de campos, runs, tabulaciones y saltos", () => {
  const [result] = extract(paragraph(
    run("Diapositiva "), field("7", "slidenum"), element("tab"),
    run("Fecha: "), field("08/12/2026", "datetime1"), element("br"), run("Fin"),
  ));
  assert.equal(result.content, "Diapositiva 7\tFecha: 08/12/2026 Fin");
});

test("incluye campos en HTML de varios párrafos y escapa su contenido", () => {
  const [result] = extract(paragraph(field("7", "slidenum")), paragraph(field("<fecha & hora>", "datetime1")));
  assert.equal(result.content, "7 <fecha & hora>");
  assert.match(result.html, />7<\/div>/);
  assert.match(result.html, /&lt;fecha &amp; hora&gt;/);
});

test("mantiene compatibilidad con campos que contienen runs y omite campos vacíos", () => {
  const [result] = extract(paragraph(element("fld", [run("12"), run("3")])));
  assert.equal(result.content, "123");
  assert.deepEqual(extract(paragraph(element("fld"))), []);
});
