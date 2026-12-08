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
  assert.equal(result.content, "Diapositiva 7\tFecha: 08/12/2026\nFin");
});

test("incluye campos en HTML de varios párrafos y escapa su contenido", () => {
  const [result] = extract(paragraph(field("7", "slidenum")), paragraph(field("<fecha & hora>", "datetime1")));
  assert.equal(result.content, "7\n<fecha & hora>");
  assert.match(result.html, />7<\/span><\/div>/);
  assert.match(result.html, /&lt;fecha &amp; hora&gt;/);
});

test("mantiene compatibilidad con campos que contienen runs y omite campos vacíos", () => {
  const [result] = extract(paragraph(element("fld", [run("12"), run("3")])));
  assert.equal(result.content, "123");
  assert.deepEqual(extract(paragraph(element("fld"))), []);
});

function styledRun(value, properties, name = "r") {
  return element(name, [element("rPr", properties.children ?? [], "", properties.attributes), text(value)]);
}

test("cada fragmento conserva fuente, tamaño, negrita y color", () => {
  const [result] = extract(paragraph(
    styledRun("Título", { attributes: { sz: "4000", b: "1" }, children: [
      element("latin", [], "", { typeface: "Georgia" }),
      element("solidFill", [element("srgbClr", [], "", { val: "FF0000" })]),
    ] }),
    styledRun("detalle", { attributes: { sz: "1000", b: "0" }, children: [
      element("latin", [], "", { typeface: "Arial" }),
      element("solidFill", [element("srgbClr", [], "", { val: "0000FF" })]),
    ] }),
    run("sin formato"),
  ));
  assert.match(result.html, /font-family:Georgia, serif;font-size:40pt;font-weight:bold;color:#FF0000">Título/);
  assert.match(result.html, /font-family:Arial, sans-serif;font-size:10pt;font-weight:normal;color:#0000FF">detalle/);
  assert.match(result.html, /font-size:18pt;font-weight:normal;color:#000000">sin formato/);
});

test("hereda valores de párrafo sin propagar estilos entre hermanos y conserva listas", () => {
  const defaults = element("defRPr", [], "", { sz: "2400", b: "1" });
  const [result] = extract(paragraph(
    element("pPr", [defaults, element("buChar", [], "", { char: "•" })]),
    styledRun("pequeño", { attributes: { sz: "1000", b: "false" } }),
    run("heredado"),
    styledRun("7", { attributes: { sz: "1400" } }, "fld"),
  ));
  assert.match(result.html, /<ul/);
  assert.match(result.html, /font-size:10pt;font-weight:normal[^>]*>pequeño/);
  assert.match(result.html, /font-size:24pt;font-weight:bold[^>]*>heredado/);
  assert.match(result.html, /font-size:14pt;font-weight:bold[^>]*>7/);
});

test("escapa texto y rechaza fuentes que intentan introducir HTML", () => {
  const [result] = extract(paragraph(styledRun('<script>&"', {
    attributes: { sz: "NaN" },
    children: [element("latin", [], "", { typeface: '\"><img src=x onerror=alert(1)>' })],
  })));
  assert.match(result.html, /font-family:Arial, sans-serif;font-size:18pt/);
  assert.match(result.html, /&lt;script&gt;&amp;&quot;/);
  assert.doesNotMatch(result.html, /<script|<img|onerror/);
});

test("los valores de un párrafo no afectan al siguiente", () => {
  const [result] = extract(
    paragraph(element("pPr", [element("defRPr", [
      element("solidFill", [element("srgbClr", [], "", { val: "FF0000" })]),
    ], "", { sz: "4000", b: "1" })]), run("Título")),
    paragraph(run("Normal")),
  );
  assert.match(result.html, /font-size:40pt;font-weight:bold;color:#FF0000">Título/);
  assert.match(result.html, /font-size:18pt;font-weight:normal;color:#000000">Normal/);
});

test("conserva saltos simples y consecutivos dentro de un único párrafo", () => {
  for (const count of [1, 2, 3]) {
    const [result] = extract(paragraph(
      run("A"), ...Array.from({ length: count }, () => element("br")), run("B"),
    ));
    assert.equal(result.content, `A${"\n".repeat(count)}B`);
    assert.equal((result.html.match(/<br\b/g) || []).length, count);
  }
});

test("conserva saltos en los extremos y separaciones entre párrafos", () => {
  const [result] = extract(
    paragraph(element("br"), run("A"), element("br")),
    paragraph(run("B")),
  );
  assert.equal(result.content, "\nA\n\nB");
  assert.match(result.html, /<br[^>]*><span[^>]*>A<\/span><br[^>]*><\/div>/);
});

function extractColoredShape({ background = "F2F8EC", reference, content = run("Texto"), theme = {} } = {}) {
  return TextExtractor.extract(element("spTree", [element("sp", [
    element("spPr", [element("solidFill", [element("srgbClr", [], "", { val: background })])]),
    ...(reference ? [element("style", [element("fontRef", [reference])])] : []),
    element("txBody", [paragraph(content)]),
  ])]), theme)[0];
}

test("el fondo claro de una forma no se usa como color del texto", () => {
  const result = extractColoredShape({ theme: { dk1: "#3B3838" } });
  assert.equal(result.font.color, "#3B3838");
  assert.match(result.html, /color:#3B3838/);
  assert.doesNotMatch(result.html, /F2F8EC/);
});

test("hereda el color de fontRef y respeta colores explícitos de cada run", () => {
  const reference = element("schemeClr", [], "", { val: "accent1" });
  const result = extractColoredShape({ reference, theme: { accent1: "#548235" } });
  assert.equal(result.font.color, "#548235");
  assert.match(result.html, /color:#548235/);
  const explicit = extractColoredShape({ reference, theme: { accent1: "#548235" }, content:
    styledRun("Blanco", { attributes: {}, children: [
      element("solidFill", [element("srgbClr", [], "", { val: "FFFFFF" })]),
    ] }),
  });
  assert.match(explicit.html, /color:#FFFFFF">Blanco/);
});

test("respeta alias de texto resueltos en el tema", () => {
  const result = extractColoredShape({
    reference: element("schemeClr", [], "", { val: "tx1" }),
    theme: { tx1: "#3B3838", dk1: "#000000" },
  });
  assert.equal(result.font.color, "#3B3838");
});

test("aplica la luminancia del PPTX a los textos y colores de cabecera", () => {
  const body = extractColoredShape({
    reference: element("schemeClr", [element("lumMod", [], "", { val: "25000" })], "", { val: "bg2" }),
    theme: { lt2: "#E7E6E6" },
  });
  assert.equal(body.font.color, "#3b3838");
  const title = extractColoredShape({
    reference: element("schemeClr", [element("lumMod", [], "", { val: "75000" })], "", { val: "accent6" }),
    theme: { accent6: "#70AD47" },
  });
  assert.equal(title.font.color, "#548235");
  const light = extractColoredShape({
    reference: element("schemeClr", [
      element("lumMod", [], "", { val: "20000" }), element("lumOff", [], "", { val: "80000" }),
    ], "", { val: "accent6" }), theme: { accent6: "#70AD47" },
  });
  assert.equal(light.font.color, "#e2f0d9");
});

test("las líneas usan el tamaño real de sus fragmentos y el espaciado del párrafo", () => {
  const [normal] = extract(paragraph(styledRun("Texto pequeño", { attributes: { sz: "1000" } })));
  assert.match(normal.html, /font-size:0;line-height:normal/);
  assert.match(normal.html, /line-height:normal;[^>]*font-size:10pt/);
  for (const [kind, value, css] of [["spcPct", "90000", "0.9"], ["spcPts", "1400", "14pt"]]) {
    const [result] = extract(paragraph(
      element("pPr", [element("lnSpc", [element(kind, [], "", { val: value })])]),
      styledRun("A", { attributes: { sz: "1000" } }), element("br"), run("B"),
    ));
    assert.ok(result.html.includes(`font-size:0;line-height:${css}`));
    assert.ok(result.html.includes(`<br style="font-size:10pt;line-height:${css}">`));
  }
});
