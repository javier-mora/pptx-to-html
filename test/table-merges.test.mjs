import assert from "node:assert/strict";
import test from "node:test";
import { rolldown } from "rolldown";

const bundle = await rolldown({ input: {
  extractor: "src/elements/TableExtractor.ts",
  renderer: "src/renderer/renderTableElement.ts",
} });
let TableExtractor, renderTableElement;
try {
  const { output } = await bundle.generate({ format: "esm" });
  for (const chunk of output) {
    const module = await import(`data:text/javascript;base64,${Buffer.from(chunk.code).toString("base64")}`);
    if (module.TableExtractor) TableExtractor = module.TableExtractor;
    if (module.renderTableElement) renderTableElement = module.renderTableElement;
  }
} finally {
  await bundle.close();
}

// Minimal namespace-aware DOM surface used by the extractor; no browser needed.
function element(localName, attributes = {}, children = []) {
  const node = {
    localName, children, parentElement: null,
    getAttribute: (name) => attributes[name] ?? null,
    getElementsByTagNameNS(namespace, name) {
      return children.flatMap((child) => [
        ...(child.localName === name ? [child] : []),
        ...child.getElementsByTagNameNS(namespace, name),
      ]);
    },
  };
  for (const child of children) child.parentElement = node;
  return node;
}

const cell = (attributes = {}, properties = []) => element("tc", attributes, [element("tcPr", {}, properties)]);

function extract(rows) {
  const tree = element("spTree", {}, [element("graphicFrame", {}, [
    element("graphicData", {}, [element("tbl", {}, [
      element("tblGrid", {}, Array.from({ length: 3 }, () => element("gridCol", { w: "952500" }))),
      ...rows.map((cells) => element("tr", {}, cells)),
    ])]),
  ])]);
  return TableExtractor.extract(tree, {})[0];
}

test("extrae combinaciones horizontales y verticales desde atributos de tc", () => {
  for (const flag of ["1", "true"]) {
    const table = extract([
      [cell({ gridSpan: "2", rowSpan: "2" }), cell({ hMerge: flag }), cell()],
      [cell({ vMerge: flag }), cell({ hMerge: flag, vMerge: flag }), cell()],
      [cell(), cell(), cell()],
    ]);
    assert.deepEqual(table.rows.map((row) => row.cells.length), [2, 1, 3]);
    assert.equal(table.rows[0].cells[0].colSpan, 2);
    assert.equal(table.rows[0].cells[0].rowSpan, 2);
    const html = renderTableElement(table);
    assert.match(html, /<td colspan="2" rowspan="2"/);
    assert.equal((html.match(/<td\b/g) || []).length, 6);
  }
});

test("las banderas falsas y las celdas normales no se omiten", () => {
  const table = extract([[cell(), cell({ hMerge: "0", vMerge: "false" }), cell({ hMerge: "false", vMerge: "0" })]]);
  assert.equal(table.rows[0].cells.length, 3);
  for (const value of table.rows[0].cells) {
    assert.equal(value.colSpan, undefined);
    assert.equal(value.rowSpan, undefined);
  }
});

test("ignora spans inválidos y propiedades de combinación fuera de tc", () => {
  for (const value of ["0", "-1", "1.5", "NaN", "Infinity", ""]) {
    const table = extract([[cell({ gridSpan: value, rowSpan: value })]]);
    assert.equal(table.rows[0].cells[0].colSpan, undefined);
    assert.equal(table.rows[0].cells[0].rowSpan, undefined);
  }
  const table = extract([[cell({}, [element("gridSpan", { val: "2" }), element("hMerge")])]]);
  assert.equal(table.rows[0].cells.length, 1);
  assert.equal(table.rows[0].cells[0].colSpan, undefined);
});
