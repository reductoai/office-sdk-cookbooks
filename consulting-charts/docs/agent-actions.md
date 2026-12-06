# Chart actions in code

Each chart action and the headless API call or state field that does it. `test/chart-actions.test.ts`,
`test/deck-actions.test.ts` and `test/shapes.test.ts` exercise them.

An agent that writes specs as JSON gets their JSON Schema from `chartSpecJsonSchema()`.

| Action | Code |
| --- | --- |
| Type over a label, Restore Linked Value | `labels: [{ series, category, text }]`, `restoreLabel(state, series, category)` |
| Delete one label, delete one category caption | `labels: [{ series, category, hidden: true }]`, `{ on: "category", category, hidden: true }` |
| Number format of one cell | `labels: [{ series, category, decimals, prefix, suffix }]`; table `cellFormats` |
| Drag a label, leader line | `labels: [{ …, dx, dy, leader: true }]` |
| Drag a waterfall segment label outside its column (level with a total label, 8pt leader) | `labels: [{ series, category, placement: "above" \| "below" }]` |
| Text direction | `categoryLabelAngle: 0 \| 90 \| 270` |
| Legend beside the plot (the default for clusters and combination charts) | `legendPosition: "right"` |
| Waterfall legend (right of the plot) and series labels left of the first column | `showLegend: true`, `seriesLabels: true` |
| Hide the 100% chart's "← 100%" marker | `hundredMarker: false` |
| Drag the axis ends or tick interval, Fit Scale to Data | `axisMin`, `axisMax`, `majorUnit`, `fitScaleToData(state)` |
| Combination chart: label a line that runs across the columns | series `labels: "all"`; a point label that finds no room beside the column takes a spot wholly inside it, in the column's text colour, never on the column's own labels or the category axis |
| Combination chart: set the secondary (right) axis ends | `secondaryAxisMin`, `secondaryAxisMax` (as `axisMin` / `axisMax`; `fitScaleToData` drops them) |
| Remove tick marks | `tickMarks: false` |
| Same Scale, reset it | `sameScale(states)`, `resetScale(state)` |
| Waterfall value line, label edits, total difference arrow | `valueLine`, `labels`, `arrows: [{ kind: "total" }]` |
| Waterfall level arrow reattached to a top or bottom, CAGR arrow | `arrows: [{ from, to, fromEnd, toEnd: "top" \| "bottom" }]`, `cagrArrows: [{ from, to }]` |
| CAGR per year on quarters, months or other non-year categories (column, line, area, waterfall) | automatic where the labels are periods (`Q1-24`, `1Q24`, `Jan-24`, `2024-01`, `H1 2024`, `FY24`); else `cagrArrows: [{ from, to, years: 1.75 }]` (without it the pill reads "per period", not "p.a.") |
| Waterfall rises and falls in two colours (each floating piece by its value's sign; totals and a first step from zero keep theirs) | `stepColors: { increase: "#16A34A", decrease: "#DC2626" }` |
| Waterfall connector deleted or reattached at a column's bottom | column `restart: true`, `reversed: true` |
| Bubble diameter = size, Bring to Front, remove a legend entry | `sizeMeasure: "diameter"`, `front: [label]`, `legendHidden: [group]` |
| Bubble size handle, show or hide the legend | `bubbleScale: 87` (percent, 0–300), `legend: true` |
| Bubble value axis: drag labels right, drag its ends, Fit Scale to Data, LOG/LIN, gridlines, insert a break | `yLabelSide: "right"`, `yMin`, `yMax`, `xMin`, `xMax` (drop both to fit), `yLog`, `gridlines: "horizontal"`, `yBreak: { from, to }` |
| Scatter chart (equal markers, a shape per group, no size) | `kind: "scatter"`, points `{ label, x, y, group }`; `size` only on a bubble chart, where it is required |
| Scatter partition line, tilted or dragged to a point | `partitions: [{ y: [a, b] }]`, `{ x: [a, b] }`, `{ from: [x, y], to: "point label" }` |
| Add labels to one area series (end labels move in; a thin band's label is boxed in its fill) | `series: [{ name, color, labels: "all" }]` with `area: true` |
| Percent toggle on a 100% chart's cell (the category's values become points of 100%) | `columns: [{ label, values, hundred: 100 }]` |
| Mekko Move to Other Series, the Other cutoff handle | `other: { series: ["B"], columns: [0] }`, `other: { cutoff: 20 }` |
| Gantt bracket, square or curly | `{ kind: "bracket", start, end, bracketStyle: "square" \| "curly", dates }` |
| Gantt shade with a bracket and its dates under the chart | `shading: [{ start, end, bracket: true }]` |
| Gantt shade bracket dragged to the top of the chart | `shading: [{ start, end, bracket: "top" }]` |
| Gantt bar running past the range (arrow end) | a bar whose `end` is after `rangeEnd` |
| Gantt Responsible label over several rows (vertical bracket) | `ownerBrackets: [{ from: "Design", to: "Test", label: "Product team" }]` |
| Gantt row with several items, dashed bar, empty row, separator | `items: [{ kind: "bar", style: "dashed", start, end }]`, `kind: "none"`, `separator: true` |
| Gantt dependency (universal connector between tasks) | `slide.addConnector({ element: gantt, point: "row:1:0\|end" }, { element: gantt, point: "row:0:0\|start" }, { route: "vertical" })`; `connectPoints(type, state)` lists the ids |
| Gantt endpoint anchor (an edge follows another item's edge) | `anchor: { end: "row:0:0\|end" }` on a row or an `items[]` entry; a task name works when no other row shares it |
| Gantt date line, week or month scale | `dateLines: [{ date, label }]`, `scale: ["month", "week"]` |
| Locale of a chart, one slide or the whole deck: decimal mark, thousands grouping, date style ("1 Mar" or "Mar 1", month names) | `locale: "en-GB"` in the state, `insertChart(deck, spec, { locale })`, `ChartDeck.create({ locale })`, `addSlide({ locale })`, `setLocale(deck, "de-DE")` |
| Chevron, pentagon, rounded rectangle, text box, process arrows | `addSmartShape(slide, spec)` (default look: white fill, 0.75pt black outline, tip and corner sizes; `fill`, `outline: null`), `addProcessArrows(slide, steps, box)` |
| Lock an edge, automatic sizing | `locked: ["top", "left"]`, `fitToText(shape)` (free top and bottom grow about the middle) |
| Align, distribute, same size, swap, group, rotate, flip, order | `alignShapes`, `distributeShapes`, `sameSize`, `swapShapes`, `groupShapes`, `ungroupShape`, `rotateShape`, `flipShape`, `orderShape` |
| Same font size | `sameFontSize(shapes)` |
| Text size of a chart or table | `fontSize: 18` (symbols, bars and spacing scale with it); a table also takes `fontSize: "fit"`, the largest size that fills its frame with double-spaced rows |
| Pictures (fit, fill, crop) and icons (SVG, recolor) | `addImage(slide, bytes, opts)`, `addIcon(slide, svg, { color })` |
| Double-click a checkbox or Harvey ball | `cycleSymbol(state)` |
| Table column width (relative weight over the automatic width; once any column has one, a column without one counts as 1) | `columns: [{ header, kind, width: 3 }]` |
| Table header over two or more columns (one bar, rule or chevron) | leave the next columns' `header` empty: `{ header: "Impact", kind: "bullets" }, { header: "", kind: "rating" }` |
| Table bulleted cell (one bullet per line, hanging indent) | column or cell kind `"bullets"`, value `"First point\nSecond point"` |
| Table rating arrow (down to up, red to green) and its legend | kind `"rating"`, values `"negative"`, `"medium-low"`, `"neutral"`, `"medium-high"`, `"positive"`; `legend: false` hides the legend |
| Table bare tick (no box) | kind `"tick"`, value `true`; `false` or empty draws nothing (`"check"` stays a checkbox) |
| Table row headers as filled blocks or a light tint | `rowHeader: "block"` or `"tint"` (of `accentColor`); `"plain"` by default |
| Table column headers as grey bars or one chevron chain | `header: "bar"` or `"chevron"`; `"rule"` by default |
| Table group bar over a run of columns | `groups: [{ label: "Transport", from: "First mile", to: "Last mile" }]` (column headers) |
| Table rules between rows | `rules: "dashed"` or `"none"`; `"solid"` by default |
| Table cell of company logos (a placeholder box per name, flowing left to right and wrapping in the cell; one size per column) | column or cell kind `"logos"`, value `"Lumora\nBrightkeel"` (one name per line) |
| Logo wall: the players of a market as placeholder boxes in groups, each box a shape named after its logo for a picture later | `kind: "logoWall"`, `groups: [{ label, logos: ["Name", …] }]`; one group with an empty `label` is a plain wall; `deck.addLogoWall` |
| Logo wall groups side by side under header bars, or stacked with label blocks at the left and rules between | `layout: "columns"` (default) or `"rows"` |
| Logo wall logos per row | `perRow: 4` sets the count for every group (a whole number of at least 1); by default each group takes the count that gives the largest boxes |
| Logo wall highlighted logo (accent border, bold name) | `highlight: ["Name"]` (names on the wall), `accentColor` |
| Logo wall name size | `fontSize` (14 by default): the largest size names and labels take; every name on the wall shares one size, stepping down together, and a name that fits no size drops with a reason |
| Bold words inside a table cell, row header or process flow box | `"Sales grow **12% a year**"` |
| Process flow row group (label on end with a bracket) | `rowGroups: [{ label: "Core processes", from: "Sourcing", to: "Selling" }]` (row titles) |
| Process flow height | fills its frame (`heightPt` or the slot): the rows of boxes share the height under the steps, text at the top of each box; in a small frame steps, groups, boxes, row group labels and the legend shrink together |
| Process flow box left out | a cell whose text is `""` draws no box |
| Process flow legend for accent-filled boxes | `legend: "Where the plan changes most"` |
| Trends table, tick matrix, value chain slide | start from `DEFAULT_TRENDS_TABLE`, `DEFAULT_TICK_MATRIX` (kind `table`) or `DEFAULT_VALUE_CHAIN` (kind `processFlow`) |
| Library: save, search, insert with source or destination formatting | `new ChartLibrary()`, `.save`, `.search`, `.insert(deck, name, { formatting })` |
| Open a deck and edit a chart | `readCharts(deck)`, `updateChart(deck, id, patch)` |
| Regenerate after a native chart data edit | `syncNativeEdits(deck)` |
| Chart or table from an Excel range | `specFromRange(kind, workbook, "Sheet1!A1:C3")` (`src/excel`) |
| Excel link: insert, update, break, alternate source | `insertLinkedChart`, `updateLinks(deck, { name: workbook })`, `breakLink`, `relinkWorkbook` |
| Text linked to a cell | `linkText(deck, shape, { name, range }, "Revenue: {}")` |
| Harvey ball or checkbox from a cell | `insertLinkedChart(deck, "symbol", …)` |
| Round Flexibly, forced rounding, CAGR | `roundFlexibly(values, decimals, total)`, `roundTo(v, 0.1, "up")`, `cagr(start, end, years)` |
| Agenda slides, rename a chapter everywhere | `deck.addAgendaSlides(chapters, { layout })`, `updateAgenda(deck, agendaId, chapters)` |
| Agenda width: the frame's width (default), a width in points, or as wide as the longest label; master bullets | `listWidth: 400` or `"fit"`, `bullets: false` |
| Save Slides | `saveSlides(deck, [0, 2])`; for a PDF, `PowerPointPresentation.toPdf` (node) |
| Decimal symbols and thousands grouping, one chart, one slide or the whole deck | `locale: "de-DE"` ("1.234,5"), `grouping: false` ("1234.5"; grouped by default), `insertChart(deck, spec, { locale, grouping })`, `addSlide({ locale, grouping })`, `setNumberFormat(deck, { locale: "de-DE", grouping })` |
| Style file | `parseStyleFile(xml).palettes`, `applyScheme(series, colors)` |
| File name and path fields | `applyFields(deck, { fileName, path })` replaces `{fileName}`, `{path}` and `{slideNumber}` on slides, layouts and masters |
| Insert a symbol glyph | `insertGlyph(shape, "check")` |

These need a person or another service, so the API does not cover them: Chart Scanner (data read from an image),
Tableau links, and the editor's drag targets and radial menus.
