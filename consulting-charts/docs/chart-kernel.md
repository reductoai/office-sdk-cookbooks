# Chart kernel

Every chart runs on one pipeline: measure, lay out, place labels, emit. Layout comes from theme tokens and measured
text, labels go through one placer, and drawing happens in one emitter. The output must be correct and read as a clean
consulting-style chart. Fewer lines is a goal.

## Principles

1. **Charts are pure functions: `state -> Scene`.** No chart code touches a slide. One emitter turns a scene into
   PowerPoint shapes. Anything can inspect a scene: tests, the placer, an SVG dump.
2. **Measure, then arrange.** Sizes come from measuring text and guides, never from a guessed share of the box
   (`avail * 0.8`, a 44pt gutter). Circular sizes (tick labels need the scale, the scale needs the plot) are solved by
   iterating to a fixed point.
3. **One of each.** One text measurer, one line height, one tick algorithm, one legend, one label placer, one 1-D
   spreader. A chart that needs a variant extends the kernel.
4. **Constants are theme tokens.** Chart code holds no layout numbers. Tokens live in `theme.ts`, are few, are named for
   what they are (tick length, label padding) and are font-relative where they scale with text. A number that only suits one chart or one data set is not a token.
5. **Hard rules never break; preferences are costs.** Labels never come within `CLEARANCE` of each other, never leave the frame and never
   cover a mark that is not theirs. When that cannot be met the label shrinks, moves out on a leader, or is dropped
   with a recorded reason. Preferences (name inside the bubble when it fits, below before above, axis from zero) set
   the order in which positions are tried.
6. **Tests assert invariants and behaviour**, over fuzzed data, sizes and font sizes: what a reader
   sees (no overlap, inside the frame, the right order), not exact coordinates.

## Pipeline and modules (`src/core/chart/`)

```
state -> domains (scale.ts) -> guides measure (guides.ts) -> dock (layout.ts, fixed point) -> marks
      -> label specs -> place (labels.ts, point-labels.ts) -> Scene (scene.ts) -> emit (emit.ts)
```

`index.ts` re-exports every module except `emit`. One concept, one implementation: if a chart needs a variant, it
is an option on the existing helper, not a second helper.

### theme.ts
Every layout token, named for what it is; em where it scales with text. `LINE_HEIGHT`, `COLORS` (+ `tint`),
`OPACITY`, `STROKE` weights, `SPACE` (tick length in pt; `pad`, `gap`, `near`, `swatch`, `tickSpace`,
`breakGap`, `symbol`, `bar` in em; `connectorEnd` in pt; `bandGap` between bars as a share of the band; `plotShare`, the share of the
box side guides leave the plot), `TICK_INTERVALS` (a value axis has at most 8 intervals: 4-8 with nice steps),
`CLEARANCE` (text to text, em: more across than down), `SHRINK` and `MIN_FONT`, `MAX_LABEL_LINES`, `LABEL_COST` (rank, leader, shape, in em), `OFFICE` (facts of
PowerPoint and Office charts: bubble sizes, marker sizes, Excel's zero rule, symbol glyphs, chevron point), `CURVE_SEGMENTS`, `GLYPH`; `THEME_FONT` (the deck's body font) and `isDark`
(a fill dark enough for white text).

### text.ts
The one text measurer in the codebase (smart shapes and slide chrome use it too). `measure(text, style, maxWidth?)`
from the Aptos advance widths the engine draws with (emit sets zero insets and the measured lines). `lineWidth`,
`lineHeight`, `em`, `longestWord`; a style with `inline` reads `**words**` as bold runs, measured and wrapped with the regular and bold
widths (`Measured.runs`, carried on the text mark for emit to set bold on those characters); `clearance(size)` and `textsMeet(a, sizeA, b, sizeB)`, the one text-on-text test (the placer, the
category axis, the point solver's pad and the invariants all use it); `SLACK`, the rounding slack when a measured width is compared with the room it was sized for. `balanced(text, style, n)` wraps into n even lines;
`sizesFor` is the shrink ladder for a size; `labelShapes` a label's shapes in preference order (1 then 2 lines at
each step); `fit(text, style, w, ...)` and `largestSize` the largest step that fits.

### geom.ts
`Pt`, `Rect`, `Disc`, `Segment`, `Shape` and their tests: `rectsMeet`, `contains`, `discMeetsRect`,
`rectInDisc`, `clipSegment` (Liang-Barsky), `segmentMeetsRect`, `segmentsCross`, `segmentMeetsDisc`,
`shapeMeetsRect`, `shapeMeetsSegment`; helpers `rectAt`, `inset`, `centre`, `right`, `bottom`, `nearestIn`,
`cubic` (Bézier points).

### scene.ts
`Scene = { width, height, marks, dropped }`. Marks: `rect` (optionally a PowerPoint `preset`), `disc`,
`line`, `path`, `text`, `marker`, `native` (a native chart pinned to `plot`; `drawn` lists what PowerPoint
will draw, for placement and checks) and `group`. Each has a `role`, an optional `key` (its datum), `breaks` (a
reference line cut under labels that cross it, see `breakUnder`) and an
`obstacle`: `hard`, `soft` (lines, paths) or `none` (gridlines). A `Stroke` is colour, weight, optional
`dash` (`dash` | `longDash`, the one dash vocabulary; emit maps it to the preset) and `arrow` (an arrowhead at
the end: line marks' only arrowhead). `flatten`, `obstacleOf`, `shapesOf`, `translate`, `texts`, `frameMark`.

### scale.ts
A `Domain` is ends, ticks, decimals and `t` (identity, log10, or squashed across a break); `scale(domain, r0, r1)`
maps it to points. `linear(lo, hi, intervals, { zero, min, max })`, `log`, `broken`. One nice-step rule
(`niceStep`: 1, 2, 2.5, 5 x 10^k), `niceFloor` (keys). `fitTicks(len, labelExtent, space)`: the tick count, at
most `TICK_INTERVALS`, fewer when the labels need the room (label room bounds the spacing, it is not its target).
Categories: `band(n, r0, r1, inner = SPACE.bandGap, outer)` with `slot(i)`, and `slotsOf(xs)` for points (halfway
to the neighbours). Time: `calendar`, `timeAxis` (tiers of calendar units for gantt), `parseDay`, ISO/US weeks.

### layout.ts
`dock(box, guides, gap)`: a `Guide` is a side, a layer, `size(plot)` and optionally `overhang(plot)`; margins only
grow between rounds, so it ends with every guide fitting. Closed-form sizers, no iteration: `fitReach(reaches,
room)` (largest k with every `a*k + b` inside room: a pie's radius, bars with labels above), `fitSpan(lo, hi,
room)` (the same for things reaching both ways from one anchor: waterfall), `reachAt`. `tracks(specs, room)`: the
one track sizer (columns, rows): each track keeps its min, the rest is shared max-min fairly up to its want, all
scaled down if the mins do not fit (`fitsTracks` tells); `offsets` lays sizes end to end.

### guides.ts
`axis({ side, scaleFor, format, fontSize, at? })`: a value axis guide and its `marks(plot, avoid?)`.
`categoryAxis`: the one category-axis guide (bars, mekko, tornado, lines, waterfall): every label in its slot, one
size for all; labels that do not fit their slot alternate on two rows, then fit-or-second-row, then every k-th at the
smallest size; `texts` may be null (hidden). It returns a guide and `specs(plot)`, label specs for the one
placement call. `legend(items, fs, maxWidth, flow)`: the one legend (a column, or rows left to right).
`fitEntries` drops entries that do not fit, with a reason. `boxText` (text in a box at the largest step that fits),
`textMark`, `line`, `breakMarks`, `harveyBall`.

### labels.ts
After Theophil and Schödl, AAAI 2006. Candidates are discrete, so one placer serves points, discs, bars and edges.

- `LabelSpec`: stable `id` (ties break on it), `text`, `key` (its own marks), `role` (labels of one role share one
  size), `priority` (category labels 1: names and totals outrank data values), `candidates` in
  preference order, optional `fixed` (hand-placed: an obstacle to the rest), `home` (reported if dropped; default
  the first candidate; it must be a spot the label could take) and `point` (a free point's label, below).
- `Candidate`: box, shape, alignment, `cost`, optional `leader`, `onOwn`, `color`.
- Generators: `touching`/`around(disc, shapes, bounds, fs, dirs?)` (touching a disc in `PREFERRED` order: below,
  above, right, left, corners; a pie passes its slice angle), `centred`, `inOrBeside` (inside a rect in white if it
  fits, sliding toward either end; else beside it, flush with the rect's ends at most; nothing for a rect thinner than
  a hairline), `besides` (its beside half), `beside(rect, text, side, fs)`, `sliding(from, dx, dy, step)`.
- `place(specs, marks, bounds, fs)`: a candidate is valid inside `bounds`, clear of other text by `CLEARANCE`, over no
  foreign hard mark (touching one is not covering it), its leader crossing none. Each role has a ladder of the sizes
  its candidates offer; a role steps down as a whole (or all short roles together) while that places more, so one
  role never mixes sizes. The label with the fewest valid candidates goes first and blocks the others' candidates; failed labels
  are promoted and the search reruns; the best run is repaired. Soft marks are crossed only when no clear spot is
  left (a sort key, not a weight; a leader across a soft mark counts as a crossing). Point specs with no clear candidate go to the point solver after the rest, with the
  marks and placed labels as obstacles (budget `CHART_BUDGET`: one ejection pass, 32 rays). Returns `{ placed,
  dropped }`; `labelMarks` turns placements into marks.
- `placeFitting(build, marks, bounds, fs)`: `place` down the shrink ladder. At each size, labels dropped or over
  soft marks wrap once to `MAX_LABEL_LINES`; tries are scouted with the point solver's ejection off and the best try
  is placed again in full. Fewest drops, then fewest soft crossings.
- `spread(items, gap, lo, hi, least)`: the 1-D spreader (least squares, pooled adjacent violators), for labels on one
  line: line ends, stacked side labels, gantt captions. Items keep `gap` (a pad between stacked names, so two wrapped
  names do not read as one) and narrow toward `least` only to fit.
- `breakUnder(marks, placement)`: cuts every `breaks` line (value lines, the gantt date line) a clearance around each
  placed label that crosses it. Use it, not the point solver, when the labels share one axis.

### point-labels.ts
`placePoints`: the scatter labelling problem. Every point's box touches its marker or sits further out on a straight
leader; no box over a box, marker, leader or hard mark, no leaders crossing, all inside the frame. Maximises labels
placed, then clear of soft marks, then closeness. A port of the fast preset of the owner's RADIAL-LNS
(sclp-autoresearch): free distances per ray as interval sets (Minkowski sums with obstacles), density-ordered
seed, ejection chains (evict at most two, rolled back on failure), soft marks opened last, then compaction. Every
length is a ratio of the median label height; budgets are `PointLabelOptions` (`RADIAL_FAST` default). Deterministic.
`test/point-labels.test.ts` checks validity and placed share on the research's benchmark suites. A crowded 90-point
scatter takes about 0.2 s end to end.

### emit.ts
`emit(scene, slide)`, the only chart file that draws. A native chart is a `native` mark: the chart computes its
`Domain`s once and gives the same numbers to the native axes and to its overlays. Extend `NativeChart` and the one
`case` in emit for a new native type (`native.ts`).
## How to port a chart (bubble as the example)

`src/core/components/bubble.ts` is the model: `bubbleScene(state): Scene` is pure, and the component's render is
`emit(bubbleScene(state), slide)`.

1. Domains: build each axis's `Domain` from the data with `linear`/`log`/`broken`/`band`. Tick count comes from
   `fitTicks` and the measured tick labels. Anything with a size in points that must fit inside the plot (bubble
   radii) widens the domain by a monotone fixed point (`axesFor` in bubble.ts).
2. Guides: `axis(...)` per axis, titles as measured text, the legend with `legend`. Give their `Guide`s to `dock`; the
   plot is what is left.
3. Marks: push scene marks in drawing order. Give each mark a `role` and, for datum marks, a `key` the label shares.
   Lines stay `soft` (gridlines, trend and partition lines: crossed only when no clear spot is left); the plot frame,
   which labels never reach, gets `obstacle: "none"`. A native chart is one `native` mark with its `drawn` marks.
4. Labels: one `LabelSpec` per label with candidates from the generators, in preference order. Call `place` once for
   every label that shares the space, push `labelMarks(placement)` and return `placement.dropped` in the scene.
5. Overrides (`LabelOverride`, for charts that have them; bubble has none): apply them to specs before placement; a
   hidden label is left out, a moved one becomes `fixed`.
6. Register the scene on the chart's case in `test/support/cases.ts` (`scene: pieScene`): the invariant test
   picks it up. `test/no-layout-literals.test.ts` checks every file in `src/core/components` already.
7. A new chart also needs a state type, a validator in `validate.ts` and a catalog entry.

## Gates

- `node --import ~/Developer/docx/node_modules/vite-plus/dist/register.js --test test/*.test.ts` passes.
- `node_modules/.bin/tsc --noEmit -p tsconfig.json` is clean.
- Scene invariants (`test/scene-invariants.test.ts`, every case with a `scene`): for each ported chart, a few hundred seeded variants of data, box
  size and font size give no two texts closer than `CLEARANCE`, one size per label role, no text outside the frame, no text over a foreign mark, and every
  dropped label has a reason.
- A ported chart file has no layout literals (`test/no-layout-literals.test.ts`: numbers other than 0, 0.5, 1, 2, 10,
  100 outside comments, strings and `DEFAULT_*` states) and is shorter than before.

## Status

Every chart is on the kernel: bubble, scatter, lines and area, pie, waterfall, mekko, tornado, the column family
(`components/column/`), gantt, table, agenda, process flow, sankey and symbols.

## Known limits

- Text may sit flush against a line it does not belong to (a value axis, a leader end): the placer's line test is the
  exact box. Padding it dropped many segment labels that sit near rules; it needs candidates that keep the pad first.
- Column family: a net step line can cross the label of a segment only a few points tall at the net level; series
  names anchor only on the last column's segments; `columnChartPoints` has no connect points for line/area charts.
- Area: a value that fits neither its band nor above the stack is dropped; a total in a narrow valley beside a steep
  rise is dropped rather than floated on a long leader (`SPACE.reach`).
- Waterfall: a level arrow's shaft takes an inner gap only where its pill fits; in very narrow frames a value label
  that slides off its column can then sit on the shaft. Wiggle value breaks draw as a straight cut; category labels that do not fit at the smallest size are
  dropped, not rotated.
- Bubble: labels wider than the grid pitch cross the hairline gridlines (soft). `SPACE.plotShare` is the one "share
  of the box" token left.
- Mekko and sankey drop values of tiny segments and labels in crowded data (with a reason); a leader candidate would
  keep more. The mekko Other hatch needs an SDK with `ShapeFill.setPatternFill`.
- Gantt: task names drop in frames too small for them at the floor size; no ellipsis fallback.
- Football: value-axis tick labels do not shrink with the row labels.
- Slide chrome in `deck.ts` (title, kicker, footer) is a fixed template with its own sizes, not theme tokens.
- Tests are not in `tsconfig.json`.

Public state types, component exports, validation and `docs/agent-actions.md` behaviour stay, unless something is
plainly wrong, in which case fix it and say so in the commit.
