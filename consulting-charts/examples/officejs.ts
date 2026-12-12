import { theme } from "./theme.ts";
import { writeFileSync } from "node:fs";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import type { Slide } from "@reductoai/pptx/officejs";
import { insertChart, readCharts } from "@reductoai/charts/pptx";
import * as gallery from "./charts.ts";
import { revenue, share, outlook, bridge, mix, valuation, markets } from "./charts.ts";

// The Node entry creates the Office.js presentation. All shapes and charts share this deck.
const deck = await PowerPointPresentation.create();
const { slideWidth: width, slideHeight: height } = deck.pageSetup;
const blank = deck.slideMasters.items[0]?.layouts.items.find((layout) => layout.name === "Blank");
const margin = 42;
const split = Math.round(width * 0.61);
const body = { left: margin, top: 125, width: width - 2 * margin, height: height - 180 };

// Compose two editable charts with native PowerPoint text and a divider on the same slide.
const overview = page("Revenue reached $146m in 2026", "Revenue and margin by year", "2026 revenue mix");
await insertChart(deck, revenue, { slide: 0, grouped: true, ...body, width: split - margin - 24 });
await insertChart(deck, share, {
  slide: 0,
  grouped: true,
  ...body,
  left: split + 24,
  width: width - split - margin - 24,
});
const divider = overview.shapes.addGeometricShape("Rectangle", {
  left: split,
  top: 94,
  width: 1,
  height: height - 146,
});
divider.fill.setSolidColor(theme.divider);
divider.lineFormat.visible = false;

// Reuse the same slide layout with one chart and an Office.js commentary column.
for (const [spec, title, caption, metric, note] of [
  [
    outlook,
    "Product revenue fell short of plan",
    "Product revenue and plan",
    "$57m",
    "The 2026 plan was $151m. Product revenue reached $94m.",
  ],
  [
    bridge,
    "Volume drove most of the revenue increase",
    "Revenue bridge",
    "+$16m",
    "Volume and pricing added $31m. Churn offset $15m of those gains.",
  ],
  [
    mix,
    "Services grew faster than product revenue",
    "Revenue by business line",
    "+73%",
    "Services rose from $30m to $52m between 2023 and 2026. Product revenue grew 52%.",
  ],
  [
    valuation,
    "All three estimates exceed the current price",
    "Valuation per share",
    "$45",
    "The transactions estimate sits between trading peers at $41 and discounted cash flow at $48.",
  ],
  [
    markets,
    "East leads the four markets in growth",
    "Growth and margin by market",
    "18%",
    "East grew three times as fast as North, with a margin of 15% versus 21% in North.",
  ],
  [
    gallery.comparison,
    "West recorded the biggest gain",
    "Dumbbell · adoption by region",
    "+19 pp",
    "Adoption in West rose from 31% to 50% between Q1 and Q4.",
  ],
  [
    gallery.slopes,
    "North overtook East in adoption",
    "Slopegraph · Q1 versus Q4",
    "64%",
    "North ended the year 21 percentage points ahead of East.",
  ],
  [
    gallery.ranks,
    "West climbed from fourth to second",
    "Bump chart · adoption rank, highest first",
    "2 places",
    "West passed South in Q3 and East in Q4.",
  ],
  [
    gallery.scores,
    "North led adoption in the second half",
    "Heatmap · darker green indicates higher adoption",
    "57%",
    "North moved into first place in Q3 and widened its lead in Q4.",
  ],
  [
    gallery.trends,
    "West gained adoption every quarter",
    "Small multiples · adoption on a common scale",
    "50%",
    "West was the only region to grow in every quarter.",
  ],
  [
    gallery.distribution,
    "West delivered the most consistent turnaround",
    "Box plot · turnaround time in days",
    "6 days",
    "West had a median of six days and the narrowest middle half of delivery times.",
  ],
  [
    gallery.drivers,
    "Two categories account for two thirds of cost",
    "Pareto · annual spend and cumulative share",
    "66%",
    "Labor and freight account for $66m of the $100m cost base.",
  ],
  [
    gallery.pipeline,
    "One in five leads converted to a sale",
    "Funnel · sales pipeline by stage",
    "20%",
    "Of 1,200 leads, 480 received proposals and 240 became customers.",
  ],
  [
    gallery.spend,
    "Labor is the largest cost category",
    "Treemap · annual spend by category",
    "$42m",
    "Labor costs equal the combined spend on freight and rent.",
  ],
  [
    gallery.dates,
    "Orders more than doubled by August",
    "Line · observations spaced by elapsed time",
    "32",
    "Orders rose from 12 in January to 32 in August despite a dip in May.",
  ],
  [
    gallery.targets,
    "Utilization beat plan in three quarters",
    "Net line and table · site utilization",
    "72%",
    "Q4 utilization exceeded plan by seven percentage points across 20 sites.",
  ],
  [
    gallery.horizontal,
    "Volume and pricing outweighed churn",
    "Horizontal waterfall · revenue bridge",
    "$146m",
    "Revenue rose by $16m after a $15m loss from churn.",
  ],
  [
    gallery.economics,
    "South had the highest cost per unit",
    "Mekko · width represents production volume",
    "$78",
    "South also produced the most units. The dashed line marks the volume-weighted average cost.",
  ],
] as const) {
  const slide = page(title, caption, "Key figures");
  const chart = await insertChart(deck, spec, {
    ...body,
    slide: deck.slides.items.length - 1,
    grouped: true,
    width: split - margin - 24,
  });
  const left = chart.box.left + chart.box.width + 48;
  text(slide, metric, left, 142, width - left - margin, 64, 44, theme.green, false, theme.headline);
  text(slide, note, left, 214, width - left - margin, 180, 16, theme.ink);
}

const bytes = await deck.toBytes();
writeFileSync("charts.pptx", bytes);
const reopened = await PowerPointPresentation.fromBytes(bytes);
if (readCharts(reopened).length !== Object.keys(gallery).length) throw new Error("Missing charts after reopening");

function page(title: string, caption: string, aside: string) {
  const slide = blank ? deck.slides.add({ layoutId: blank.id }) : deck.slides.add();
  slide.background.fill.setSolidFill({ color: "#FFFFFF" });
  text(slide, title, margin, 28, body.width, 52, 31, theme.forest, false, theme.headline);

  text(slide, caption, margin, 90, split - margin - 24, 28, 14, theme.forest, true);
  text(slide, aside, split + 24, 90, width - split - margin - 24, 28, 14, theme.forest, true);
  text(
    slide,
    "Illustrative data     /     " + deck.slides.items.length,
    margin,
    height - 30,
    body.width,
    20,
    10,
    theme.muted,
  );
  return slide;
}

function text(
  slide: Slide,
  value: string,
  left: number,
  top: number,
  width: number,
  height: number,
  size: number,
  color: string,
  bold = false,
  name: string = theme.body,
) {
  const shape = slide.shapes.addTextBox(value, { left, top, width, height });
  shape.fill.clear();
  shape.lineFormat.visible = false;
  const frame = shape.textFrame;
  frame.leftMargin = frame.rightMargin = frame.topMargin = frame.bottomMargin = 0;
  frame.verticalAlignment = "Top";
  frame.wordWrap = true;
  frame.textRange.paragraphFormat.horizontalAlignment = "Left";
  Object.assign(frame.textRange.font, { name, size, color, bold });
}
