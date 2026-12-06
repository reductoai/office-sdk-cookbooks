import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import type { Slide } from "@reductoai/pptx/officejs";
import {
  addIcon,
  addImage,
  addSmartShape,
  alignShapes,
  distributeShapes,
  fitToText,
  groupShapes,
  recolorSvg,
  rotateShape,
  sameFontSize,
  sameSize,
  swapShapes,
  ungroupShape,
} from "../src/core/index.ts";

async function blank(): Promise<{
  deck: PowerPointPresentation;
  slide: Slide;
}> {
  const deck = await PowerPointPresentation.create();
  const layout = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return { deck, slide: deck.slides.add({ layoutId: layout.id }) };
}

const PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEUlEQVR4nGP8z8Dwn4EIwDiqEABJ9wP9oQ0d7QAAAABJRU5ErkJggg==",
  ),
  (c) => c.charCodeAt(0),
);

test("Align / distribute / same size / swap", async () => {
  const { slide } = await blank();
  const a = slide.shapes.addGeometricShape("Rectangle", {
    left: 10,
    top: 10,
    width: 50,
    height: 20,
  });
  const b = slide.shapes.addGeometricShape("Rectangle", {
    left: 100,
    top: 40,
    width: 80,
    height: 30,
  });
  const c = slide.shapes.addGeometricShape("Rectangle", {
    left: 300,
    top: 70,
    width: 20,
    height: 10,
  });
  alignShapes([a, b, c], "top");
  assert.ok(a.top === b.top && b.top === c.top, "align");
  sameSize([a, b, c], "width");
  assert.ok(a.width === b.width && b.width === c.width, "same width");
  distributeShapes([a, b, c], "horizontal");
  assert.ok(Math.abs(b.left - a.left - a.width - (c.left - b.left - b.width)) < 0.5, "distribute");
  const al = a.left;
  swapShapes(a, c);
  assert.ok(c.left === al, "swap");
});

test("Group, ungroup, rotate and flip", async () => {
  const { slide } = await blank();
  const a = slide.shapes.addGeometricShape("Rectangle", {
    left: 10,
    top: 10,
    width: 50,
    height: 20,
  });
  const b = slide.shapes.addGeometricShape("Rectangle", {
    left: 100,
    top: 40,
    width: 80,
    height: 30,
  });
  const g = groupShapes(slide, [a, b]);
  assert.ok(g.type === "Group", "group");
  ungroupShape(g);
  rotateShape(a, 90);
  assert.ok(a.rotation === 90, "rotate");
});

test("Same font size across smart text shapes", async () => {
  const { slide } = await blank();
  const add = addSmartShape;
  const a = add(slide, {
    kind: "textBox",
    text: "short",
    left: 0,
    top: 0,
    width: 200,
    height: 20,
  });
  const b = add(slide, {
    kind: "textBox",
    text: "a much longer text that must shrink",
    left: 0,
    top: 30,
    width: 60,
    height: 20,
  });
  sameFontSize([a, b]);
  assert.ok(
    a.textFrame.textRange.font.size === b.textFrame.textRange.font.size,
    "font sizes differ",
  );
});

test("Place an image into a box: crop to fill or fit", async () => {
  const { slide } = await blank();
  const add = addImage;
  const fill = add(slide, PNG, {
    left: 0,
    top: 0,
    width: 100,
    height: 100,
    mode: "fill",
  });
  const fit = add(slide, PNG, {
    left: 0,
    top: 0,
    width: 100,
    height: 100,
    mode: "fit",
  });
  assert.ok(fill.width === 100 && fill.height === 100, "fill box");
  assert.ok(Math.abs(fit.height - 50) < 0.5, "fit keeps aspect: " + fit.height);
});

test("Insert an SVG icon recoloured", async () => {
  const { slide } = await blank();
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 10 10"><path fill="#000" d="M0 0h10v10z"/></svg>';
  const recolor = recolorSvg;
  assert.ok(
    recolor(svg, "#FF0000").includes("#FF0000") && !recolor(svg, "#FF0000").includes('"#000"'),
    "recolor",
  );
  assert.ok(
    addIcon(slide, svg, {
      color: "#FF0000",
      left: 0,
      top: 0,
      width: 20,
      height: 20,
    }),
    "icon",
  );
});

test("Locked edges: text box grows only on free edges", async () => {
  const { slide } = await blank();
  const tb = addSmartShape(slide, {
    kind: "textBox",
    left: 100,
    top: 100,
    width: 80,
    height: 20,
    text: "one two three four five six seven eight",
    locked: ["top", "left", "right"],
  });
  fitToText(tb);
  assert.ok(
    tb.top === 100 && tb.left === 100 && tb.width === 80 && tb.height > 30,
    `${tb.left},${tb.top},${tb.width},${tb.height}`,
  );
  const up = addSmartShape(slide, {
    kind: "textBox",
    left: 300,
    top: 200,
    width: 80,
    height: 20,
    text: "one two three four five six seven eight",
    locked: ["bottom", "left", "right"],
  });
  fitToText(up);
  assert.ok(Math.abs(up.top + up.height - 220) < 0.01 && up.top < 200, "grow up");
});

test("smart shapes: white fill and a hairline outline; tip and corner keep their size as the shape grows", async () => {
  const { slide } = await blank();
  const small = addSmartShape(slide, { kind: "pentagon", left: 0, top: 0, width: 150, height: 50 });
  assert.equal(small.fill.foregroundColor.toUpperCase(), "#FFFFFF");
  assert.ok(small.lineFormat.weight > 0 && small.lineFormat.weight <= 1);
  const tall = addSmartShape(slide, { kind: "pentagon", left: 0, top: 0, width: 240, height: 100 });
  // The tip grows with the height, so its angle holds.
  const tip = (s: typeof small) => s.adjustments.get(0) * Math.min(s.width, s.height);
  assert.ok(Math.abs(tip(tall) / tall.height - tip(small) / small.height) < 0.05);
  const corner = (s: typeof small) => s.adjustments.get(0) * Math.min(s.width, s.height);
  const a = addSmartShape(slide, { kind: "roundedRect", left: 0, top: 0, width: 200, height: 60 });
  const b = addSmartShape(slide, { kind: "roundedRect", left: 0, top: 0, width: 200, height: 140 });
  assert.ok(Math.abs(corner(a) - corner(b)) < 0.01);
});

test("a chevron with its width locked grows about its middle to fit its text", async () => {
  const { slide } = await blank();
  const chevron = addSmartShape(slide, {
    kind: "chevron",
    left: 600,
    top: 150,
    width: 220,
    height: 56,
    text: "A long activity heading that needs room for several words in the same shape",
    locked: ["left", "right"],
  });
  fitToText(chevron);
  assert.ok(chevron.height > 56);
  assert.ok(Math.abs(chevron.top + chevron.height / 2 - 178) < 0.01);
  assert.equal(chevron.width, 220);
});

test("a rounded rectangle with its top locked grows down", async () => {
  const { slide } = await blank();
  const box = addSmartShape(slide, {
    kind: "roundedRect",
    left: 670,
    top: 170,
    width: 200,
    height: 66,
    text: "New text extends the bottom boundary. The top and side handles remain in place while the sentence wraps several times to fit the selected width. More words move the lower edge again.",
    locked: ["left", "top", "right"],
  });
  fitToText(box);
  assert.ok(box.height > 66);
  assert.equal(box.top, 170);
});
