import assert from "node:assert/strict";
import test from "node:test";
import { rolldown } from "rolldown";

const bundle = await rolldown({ input: "src/core/XmlHelper.ts" });
let XmlHelper;
try {
  const { output } = await bundle.generate({ format: "esm" });
  ({ XmlHelper } = await import(
    `data:text/javascript;base64,${Buffer.from(output[0].code).toString("base64")}`
  ));
} finally {
  await bundle.close();
}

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

function transform(x, y, cx, cy, rotation = 0, childSpace) {
  return element("xfrm", { rot: String(rotation * 60000) }, [
    element("off", { x: String(x), y: String(y) }),
    element("ext", { cx: String(cx), cy: String(cy) }),
    ...(childSpace ? [
      element("chOff", { x: String(childSpace[0]), y: String(childSpace[1]) }),
      element("chExt", { cx: String(childSpace[2]), cy: String(childSpace[3]) }),
    ] : []),
  ]);
}

function shape(x = 0, y = 0, rotation = 0) {
  return element("sp", {}, [element("spPr", {}, [transform(x, y, 40, 20, rotation)])]);
}

function group(child, rotation = 90, childSpace = [0, 0, 200, 200]) {
  return element("grpSp", {}, [
    element("grpSpPr", {}, [transform(100, 200, 200, 200, rotation, childSpace)]), child,
  ]);
}

function check(actual, expected) {
  for (const [key, value] of Object.entries(expected)) {
    assert.ok(Math.abs((actual[key] ?? 0) - value) < 1e-8,
      `${key}: expected ${value}, got ${actual[key]}`);
  }
}

test("la posición gira alrededor del centro del grupo, conservando el tamaño", () => {
  for (const [angle, x, y] of [[90, 270, 210], [-90, 90, 370], [180, 260, 380]]) {
    const child = shape();
    const tree = element("spTree", {}, [group(child, angle)]);
    check(XmlHelper.getAbsoluteTransform(child, tree), { x, y, cx: 40, cy: 20, rotationDeg: angle });
  }
});

test("aplica escala y chOff antes de girar y suma la rotación propia", () => {
  const child = shape(10, 20, 30);
  const tree = element("spTree", {}, [group(child, 90, [10, 20, 100, 100])]);
  check(XmlHelper.getAbsoluteTransform(child, tree), { x: 240, y: 220, cx: 80, cy: 40, rotationDeg: 120 });
});

test("compone las posiciones de grupos rotados anidados", () => {
  const child = shape();
  const inner = group(child);
  const outer = element("grpSp", {}, [
    element("grpSpPr", {}, [transform(0, 0, 400, 400, 90, [0, 0, 400, 400])]), inner,
  ]);
  const tree = element("spTree", {}, [outer]);
  // Inner center (290,220), then outer rotation about (200,200): (180,290).
  check(XmlHelper.getAbsoluteTransform(child, tree), { x: 160, y: 280, cx: 40, cy: 20, rotationDeg: 180 });
});

test("mantiene las coordenadas sin grupos y la escala de grupos sin rotación", () => {
  const plain = shape(10, 20, 15);
  const tree = element("spTree", {}, [plain]);
  check(XmlHelper.getAbsoluteTransform(plain, tree), { x: 10, y: 20, cx: 40, cy: 20, rotationDeg: 15 });
  const child = shape(20, 40);
  const grouped = element("spTree", {}, [group(child, 0, [10, 20, 100, 50])]);
  check(XmlHelper.getAbsoluteTransform(child, grouped), { x: 120, y: 280, cx: 80, cy: 80, rotationDeg: 0 });
});

async function loadModule(input) {
  const build = await rolldown({ input });
  try {
    const { output } = await build.generate({ format: "esm" });
    return await import(`data:text/javascript;base64,${Buffer.from(output[0].code).toString("base64")}`);
  } finally { await build.close(); }
}
const { ShapeExtractor } = await loadModule("src/elements/ShapeExtractor.ts");
const { renderShapeElement } = await loadModule("src/renderer/renderShapeElement.ts");

test("el conector de cinco tramos respeta ajustes externos y la inversión horizontal", () => {
  const xfrm = transform(0, 0, 952500, 952500);
  const originalGet = xfrm.getAttribute;
  xfrm.getAttribute = (name) => name === "flipH" ? "1" : originalGet(name);
  const connector = element("cxnSp", {}, [element("spPr", {}, [xfrm,
    element("prstGeom", { prst: "bentConnector5" }, [element("avLst", {}, [
      element("gd", { name: "adj1", fmla: "val -3075" }),
      element("gd", { name: "adj2", fmla: "val 50000" }),
      element("gd", { name: "adj3", fmla: "val 103075" }),
    ])]), element("ln", {}, [element("tailEnd", { type: "triangle" })]),
  ])]);
  const [result] = ShapeExtractor.extract(element("spTree", {}, [connector]), {});
  const points = result.connectorPoints;
  check(points[0], { x: 100, y: 0 });
  check(points[1], { x: 103.075, y: 0 });
  check(points[2], { x: 103.075, y: 50 });
  check(points[3], { x: -3.075, y: 50 });
  check(points[4], { x: -3.075, y: 100 });
  check(points[5], { x: 0, y: 100 });
  const html = renderShapeElement(result);
  assert.match(html, /marker-end="url\(#mend-/);
  assert.doesNotMatch(html, /marker-start=/);
  assert.match(html, /overflow="visible"/);
});

test("un conector recto conserva la dirección diagonal al invertir verticalmente", () => {
  const xfrm = element("xfrm", { flipV: "true" }, [element("off", { x: "0", y: "0" }), element("ext", { cx: "100", cy: "100" })]);
  const connector = element("cxnSp", {}, [element("spPr", {}, [xfrm, element("prstGeom", { prst: "straightConnector1" })])]);
  const [result] = ShapeExtractor.extract(element("spTree", {}, [connector]), {});
  assert.deepEqual(result.connectorPoints, [{ x: 0, y: 100 }, { x: 100, y: 0 }]);
});
