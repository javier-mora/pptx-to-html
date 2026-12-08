import assert from "node:assert/strict";
import test from "node:test";
import { rolldown } from "rolldown";

// Exercise the internal renderer without adding it to the public package API.
const bundle = await rolldown({ input: "src/renderer/renderChartElement.ts" });
let renderChartElement;
try {
  const { output } = await bundle.generate({ format: "esm" });
  ({ renderChartElement } = await import(
    `data:text/javascript;base64,${Buffer.from(output[0].code).toString("base64")}`
  ));
} finally {
  await bundle.close();
}

function chart(chartType, overrides = {}) {
  return {
    chartType,
    position: { x: 0, y: 0 },
    size: { width: 4762500, height: 2857500 },
    categories: ["A", "B"],
    series: [{ values: [1, 2], points: [{ x: 1, y: 2 }] }],
    showLegend: true,
    showDataLabels: true,
    ...overrides,
  };
}

test("rechaza colores maliciosos en series, paletas y puntos de todos los gráficos", () => {
  const attacks = [
    '#fff"/><image href="x" onerror="alert(1)"/><path fill="',
    '#fff" onmouseover="alert(1)',
    "url(https://attacker.invalid/color.svg#paint)",
  ];
  for (const chartType of ["column", "bar", "line", "area", "pie", "scatter"]) {
    for (const color of attacks) {
      for (const source of ["series", "palette", "points"]) {
        const el = chart(chartType);
        if (source === "series") el.series[0].color = color;
        if (source === "palette") el.palette = [color];
        if (source === "points") el.series[0].ptColors = [color];
        const html = renderChartElement(el);
        assert.doesNotMatch(html, /<image|onerror|onmouseover|attacker\.invalid|alert\(/i,
          `${chartType}: ${source}`);
        assert.match(html, /#4e79a7/);
      }
    }
  }
});

test("conserva los colores válidos de series y sus leyendas", () => {
  for (const chartType of ["column", "bar", "line", "area", "pie", "scatter"]) {
    const el = chart(chartType);
    el.series[0].color = "#12345680";
    assert.match(renderChartElement(el), /(?:fill|stroke)="#12345680"/);
  }
});

test("conserva paletas y colores por punto y usa la serie si un punto es inválido", () => {
  assert.match(renderChartElement(chart("column", { palette: ["#abcdef"] })), /fill="#abcdef"/);
  const el = chart("pie");
  el.series[0].color = "#123456";
  el.series[0].ptColors = ["#fedcba", 'bad"color'];
  const html = renderChartElement(el);
  assert.match(html, /fill="#fedcba"/);
  assert.match(html, /fill="#123456"/);
  assert.doesNotMatch(html, /bad/);
});
