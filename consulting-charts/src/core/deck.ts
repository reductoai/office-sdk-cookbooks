import { insertComponent } from "@reductoai/pptx/components";
import { PowerPointPresentation, type Slide } from "@reductoai/pptx/officejs";
import {
  DEFAULT_CONNECTOR,
  PALETTES,
  SYMBOL_SIZE,
  connectPoints,
  connectorBox,
  connectorComponent,
  type AgendaState,
  type BubbleMatrixState,
  type ConnectorState,
  type GanttState,
  type MekkoState,
  type PaletteKey,
  type PieState,
  type ProcessFlowState,
  type SankeyState,
  type StackedColumnState,
  type SymbolState,
  type TableState,
  type LogoWallState,
  type TornadoState,
  type WaterfallState,
} from "./components/index.ts";
import { THEME_FONT } from "./chart/theme.ts";
import { lineWidth } from "./chart/text.ts";
import { insertChart, type ChartBox, type PlacedChart } from "./insert.ts";
import type { ChartSpec } from "./spec.ts";

export type SlideChromeOptions = {
  /** Small pill/kicker tag above the title (e.g. "Wealth", "Executive Summary"). */
  kicker?: string;
  /** Bold action title summarizing the slide takeaway. */
  title: string;
  /** Optional subtitle / scope line below the title. */
  subtitle?: string;
  /** Footer source line (e.g. "Source: Company filings; internal analysis"). */
  source?: string;
  /** Optional left-footer firm/brand mark (e.g. "Acme Corp"). */
  brand?: string;
};

export type ChartSlot = "full" | "left" | "right";

/** One end of a connector: a component chart on the slide and the id of one of its connect points. */
export type ConnectorAnchor = { element: PlacedChart; point: string };

export type AddChartOptions = {
  /** Named consulting layout slot, scaled to the deck's slide size. Default `"full"`. */
  slot?: ChartSlot;
  /** Optional chart header rendered with a crisp consulting underline above the chart. */
  chartTitle?: string;
  /** Override explicit placement in points. */
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  id?: string;
  /** Wrap native `c:chart` charts in a `p:grpSp` component carrier (default false = top-level native siblings). */
  grouped?: boolean;
};

const MARGIN = 48;
const GUTTER = 32;

/** The slot boxes of a slide `w` by `h` points: 864×412 for the full slot on a 960×540 slide. */
function slotBoxes(w: number, h: number): Record<ChartSlot, ChartBox> {
  const half = (w - 2 * MARGIN - GUTTER) / 2;
  return {
    full: { left: MARGIN, top: 92, width: w - 2 * MARGIN, height: h - 128 },
    left: { left: MARGIN, top: 116, width: half, height: h - 152 },
    right: { left: MARGIN + half + GUTTER, top: 116, width: half, height: h - 152 },
  };
}

/** What every slide of a deck shares. */
type DeckStyle = {
  palette: PaletteKey;
  locale?: string;
  grouping?: boolean;
  titleFont: string;
  brand?: string;
};

/** Handle for adding charts and callouts to a single consulting slide. */
export class ChartSlide {
  readonly #deck: PowerPointPresentation;
  readonly #slide: Slide;
  readonly #slideIndex: number;
  readonly #style: DeckStyle;

  constructor(deck: PowerPointPresentation, slide: Slide, slideIndex: number, style: DeckStyle) {
    this.#deck = deck;
    this.#slide = slide;
    this.#slideIndex = slideIndex;
    this.#style = style;
  }

  get slide(): Slide {
    return this.#slide;
  }

  get index(): number {
    return this.#slideIndex;
  }

  async addChart(spec: ChartSpec, opts: AddChartOptions = {}): Promise<PlacedChart> {
    const slot = opts.slot ?? "full";
    const { slideWidth, slideHeight } = this.#deck.pageSetup;
    const base = slotBoxes(slideWidth, slideHeight)[slot];
    const hasTitle = Boolean(opts.chartTitle);
    const left = opts.left ?? base.left;
    const width = opts.width ?? base.width;
    const titleOffset = hasTitle ? 24 : 0;
    const top = opts.top ?? base.top + (slot === "full" ? titleOffset : 0);
    const height = opts.height ?? base.height - (slot === "full" ? titleOffset : 0);

    if (opts.chartTitle) {
      const titleY = top - 24;
      addLabel(
        this.#slide,
        opts.chartTitle,
        { left, top: titleY, width, height: 18 },
        { size: 11, color: "#0F172A", bold: true, align: "Center", valign: "Bottom" },
      );
      const rule = this.#slide.shapes.addLine("Straight", {
        left,
        top: titleY + 20,
        width,
        height: 0,
      });
      rule.lineFormat.color = "#334155";
      rule.lineFormat.weight = 0.75;
    }

    return insertChart(this.#deck, spec, {
      slide: this.#slideIndex,
      left,
      top,
      width,
      height,
      id: opts.id,
      palette: this.#style.palette,
      locale: this.#style.locale,
      grouping: this.#style.grouping,
      grouped: opts.grouped,
    });
  }

  addStackedColumn(
    state: Partial<StackedColumnState> & Pick<StackedColumnState, "series" | "columns">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "stackedColumn", state }, opts);
  }

  addWaterfall(
    state: Partial<WaterfallState> & Pick<WaterfallState, "series" | "columns">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "waterfall", state }, opts);
  }

  addMekko(
    state: Partial<MekkoState> & Pick<MekkoState, "series" | "columns">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "mekko", state }, opts);
  }

  addGantt(state: Partial<GanttState> & Pick<GanttState, "rows">, opts?: AddChartOptions) {
    return this.addChart({ kind: "gantt", state }, opts);
  }

  addTornado(state: Partial<TornadoState> & Pick<TornadoState, "rows">, opts?: AddChartOptions) {
    return this.addChart({ kind: "tornado", state }, opts);
  }

  addBubbleMatrix(
    state: Partial<BubbleMatrixState> & Pick<BubbleMatrixState, "points">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "bubble", state }, opts);
  }

  addSankey(state: Partial<SankeyState> & Pick<SankeyState, "links">, opts?: AddChartOptions) {
    return this.addChart({ kind: "sankey", state }, opts);
  }

  addTable(
    state: Partial<TableState> & Pick<TableState, "columns" | "rows">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "table", state }, opts);
  }

  /** A logo wall: a placeholder box per company, named after it, in groups; a person swaps real logos in later. */
  addLogoWall(state: Partial<LogoWallState> & Pick<LogoWallState, "groups">, opts?: AddChartOptions) {
    return this.addChart({ kind: "logoWall", state }, opts);
  }

  /** An agenda element; give every copy the same `chapters` and `agendaId`, and set `current` per slide. */
  addAgenda(state: Partial<AgendaState> & Pick<AgendaState, "chapters">, opts?: AddChartOptions) {
    return this.addChart({ kind: "agenda", state }, opts);
  }

  /** A process flow: a pentagon and chevrons over rows of text boxes, with optional group bars. */
  addProcessFlow(
    state: Partial<ProcessFlowState> & Pick<ProcessFlowState, "steps">,
    opts?: AddChartOptions,
  ) {
    return this.addChart({ kind: "processFlow", state }, opts);
  }

  /**
   * A universal connector between a point of each of two elements on this slide. `connectPoints` lists
   * an element's points: segment corners and column bases on column charts, slice edges on pies, and box points on all.
   */
  async addConnector(
    from: ConnectorAnchor,
    to: ConnectorAnchor,
    style: Partial<Pick<ConnectorState, "route" | "arrows" | "dash" | "color" | "weight">> = {},
  ): Promise<PlacedChart> {
    const g = connectorBox(this.#endOf(from), this.#endOf(to));
    const state: ConnectorState = {
      ...DEFAULT_CONNECTOR,
      ...style,
      from: { element: from.element.id, point: from.point },
      to: { element: to.element.id, point: to.point },
      widthPt: g.widthPt,
      heightPt: g.heightPt,
      a: g.a,
      b: g.b,
    };
    const info = await insertComponent(this.#deck, connectorComponent, state, {
      slide: this.#slideIndex,
      left: g.left,
      top: g.top,
    });
    const box = { left: g.left, top: g.top, width: g.widthPt, height: g.heightPt };
    return { id: info.id, type: info.type, slide: info.slide, state, box, component: info };
  }

  #endOf({ element, point }: ConnectorAnchor) {
    const name = `${element.type}:${element.id}`;
    // The editor follows a connector's ends by component id, so native siblings cannot anchor one.
    if (!element.component)
      throw new Error(`${name} is not a component; add it with grouped: true.`);
    if (element.slide !== this.#slideIndex) throw new Error(`${name} is not on this slide.`);
    const p = connectPoints(element.type, element.state).find((x) => x.id === point);
    if (!p) throw new Error(`connector point "${point}" is not on ${name}.`);
    const { box } = element;
    const size = element.state as { widthPt?: number; heightPt?: number };
    return {
      x: box.left + p.x * (size.widthPt ? box.width / size.widthPt : 1),
      y: box.top + p.y * (size.heightPt ? box.height / size.heightPt : 1),
    };
  }

  /** A pie, or a doughnut when `holePct` is above 0. */
  addPie(state: Partial<PieState> & Pick<PieState, "slices">, opts?: AddChartOptions) {
    return this.addChart({ kind: "pie", state }, opts);
  }

  /** A standalone Harvey ball or checkbox at `left`, `top`; `size` is its diameter or side (default 14.75pt). */
  addSymbol(
    state: Partial<SymbolState> & Pick<SymbolState, "kind">,
    opts: { left: number; top: number; size?: number; id?: string },
  ) {
    const size = opts.size ?? SYMBOL_SIZE[state.kind];
    return this.addChart(
      { kind: "symbol", state: { sizePt: size, ...state } },
      { left: opts.left, top: opts.top, width: size, height: size, id: opts.id },
    );
  }
}

export type DeckOptions = {
  palette?: PaletteKey;
  /** Left footer mark on every slide, such as "Acme Corp". */
  brand?: string;
  /** The BCP 47 locale of every chart's numbers and dates, such as "de-DE" (see a chart's `locale`). Default "en-US". */
  locale?: string;
  /** Whether every chart groups thousands (see a chart's `grouping`). Default true. */
  grouping?: boolean;
  /** The action title's font. Default Georgia. */
  titleFont?: string;
};

export type AddSlideOptions = SlideChromeOptions & {
  /** The slide layout by name. Default "Blank", else the master's first layout. */
  layout?: string;
  /** This slide's chart locale, over the deck's. */
  locale?: string;
  /** This slide's thousands grouping, over the deck's. */
  grouping?: boolean;
};

/** High-level fluent builder for agents generating corporate consulting presentations. */
export class ChartDeck {
  readonly #deck: PowerPointPresentation;
  readonly #style: DeckStyle;
  /** A blank deck paints white slides; a template keeps its masters' backgrounds. */
  readonly #paintBackground: boolean;

  private constructor(deck: PowerPointPresentation, opts: DeckOptions, paintBackground: boolean) {
    this.#deck = deck;
    this.#style = {
      palette: opts.palette ?? "navy",
      locale: opts.locale,
      grouping: opts.grouping,
      titleFont: opts.titleFont ?? "Georgia",
      brand: opts.brand,
    };
    this.#paintBackground = paintBackground;
  }

  /** A deck on PowerPoint's default 16:9 Office Theme. */
  static async create(opts: DeckOptions = {}): Promise<ChartDeck> {
    return new ChartDeck(await PowerPointPresentation.create(), opts, true);
  }

  /** A deck that adds its slides to `deck`, such as a client template, at its slide size. */
  static from(deck: PowerPointPresentation, opts: DeckOptions = {}): ChartDeck {
    return new ChartDeck(deck, opts, false);
  }

  /** A deck that adds its slides to the .pptx or .potx `bytes`. */
  static async fromBytes(bytes: Uint8Array, opts: DeckOptions = {}): Promise<ChartDeck> {
    return ChartDeck.from(await PowerPointPresentation.fromBytes(bytes), opts);
  }

  get presentation(): PowerPointPresentation {
    return this.#deck;
  }

  addSlide(chrome: AddSlideOptions): ChartSlide {
    const layouts = this.#deck.slideMasters.items[0]?.layouts.items ?? [];
    const name = chrome.layout ?? "Blank";
    const layout = layouts.find((l) => l.name === name);
    if (chrome.layout && !layout) throw new Error(`no slide layout "${name}"`);
    const slide = layout ? this.#deck.slides.add({ layoutId: layout.id }) : this.#deck.slides.add();
    if (this.#paintBackground) slide.background.fill.setSolidFill({ color: "#FFFFFF" });
    const slideIndex = this.#deck.slides.items.length - 1;
    drawChrome(slide, slideIndex, chrome, this.#style, this.#deck.pageSetup);
    const style = { ...this.#style };
    if (chrome.locale) style.locale = chrome.locale;
    if (chrome.grouping !== undefined) style.grouping = chrome.grouping;
    return new ChartSlide(this.#deck, slide, slideIndex, style);
  }

  /**
   * Insert Agenda: a table-of-contents slide, then one slide per top-level chapter with its agenda
   * highlighting that chapter; every copy shares one \`agendaId\`, so \`updateAgenda\` keeps them in step.
   */
  async addAgendaSlides(
    chapters: AgendaState["chapters"],
    opts: {
      layout?: string;
      title?: string;
      agendaId?: string;
      toc?: boolean;
      state?: Partial<AgendaState>;
    } = {},
  ): Promise<ChartSlide[]> {
    const agendaId = opts.agendaId ?? `agenda-${Date.now().toString(36)}`;
    const currents = [
      ...(opts.toc === false ? [] : [null]),
      ...chapters.filter((c) => c.level === 0).map((c) => c.title),
    ];
    const out: ChartSlide[] = [];
    for (const current of currents) {
      const s = this.addSlide({ title: opts.title ?? current ?? "Agenda", layout: opts.layout });
      await s.addAgenda({ ...opts.state, chapters, current, agendaId } as AgendaState);
      out.push(s);
    }
    return out;
  }

  toBytes(): Promise<Uint8Array> {
    return this.#deck.toBytes();
  }
}

/** Kicker, action title, subtitle and the footer's brand, source and page number. */
function drawChrome(
  slide: Slide,
  slideIndex: number,
  chrome: SlideChromeOptions,
  style: DeckStyle,
  page: { slideWidth: number; slideHeight: number },
): void {
  const width = page.slideWidth - 2 * MARGIN;
  const footerTop = page.slideHeight - 26;
  let titleTop = 22;
  if (chrome.kicker) {
    const kickerBox = slide.shapes.addGeometricShape("Rectangle", {
      left: MARGIN,
      top: 12,
      width: Math.max(76, lineWidth(chrome.kicker, { size: 8, bold: true }) + 18),
      height: 15,
    });
    kickerBox.fill.setSolidColor("#0F172A");
    kickerBox.lineFormat.visible = false;
    const tf = kickerBox.textFrame;
    tf.leftMargin = 6;
    tf.rightMargin = 6;
    tf.topMargin = 0;
    tf.bottomMargin = 0;
    tf.verticalAlignment = "Middle";
    tf.textRange.text = chrome.kicker;
    tf.textRange.paragraphFormat.horizontalAlignment = "Center";
    Object.assign(tf.textRange.font, { name: THEME_FONT, size: 8, bold: true, color: "#FFFFFF" });
    titleTop = 31;
  }

  addLabel(
    slide,
    chrome.title,
    { left: MARGIN, top: titleTop, width, height: 34 },
    { size: 20, color: "#0F172A", font: style.titleFont, align: "Left", valign: "Top" },
  );

  if (chrome.subtitle) {
    addLabel(
      slide,
      chrome.subtitle,
      { left: MARGIN, top: titleTop + 34, width, height: 18 },
      {
        size: 10.5,
        color: PALETTES[style.palette].total,
        bold: true,
        align: "Left",
        valign: "Top",
      },
    );
  }

  const brand = chrome.brand ?? style.brand;
  const muted = "#64748B";
  if (brand) {
    addLabel(
      slide,
      brand,
      { left: MARGIN, top: footerTop, width: 140, height: 14 },
      { size: 7.5, color: muted, bold: true, align: "Left" },
    );
  }
  if (chrome.source) {
    addLabel(
      slide,
      chrome.source,
      { left: brand ? MARGIN + 148 : MARGIN, top: footerTop, width: width - 214, height: 14 },
      { size: 7.5, color: muted, align: "Left" },
    );
  }
  addLabel(
    slide,
    String(slideIndex + 1),
    { left: page.slideWidth - MARGIN - 36, top: footerTop, width: 36, height: 14 },
    { size: 8, color: muted, bold: true, align: "Right" },
  );
}

/** A borderless text box with no insets, for slide chrome. */
export function addLabel(
  slide: Slide,
  text: string,
  box: { left: number; top: number; width: number; height: number },
  opts: {
    size: number;
    color: string;
    bold?: boolean;
    font?: string;
    align?: "Left" | "Center" | "Right";
    valign?: "Top" | "Middle" | "Bottom";
  },
) {
  const tb = slide.shapes.addTextBox(text, box);
  tb.fill.clear();
  tb.lineFormat.visible = false;
  const tf = tb.textFrame;
  tf.leftMargin = tf.rightMargin = tf.topMargin = tf.bottomMargin = 0;
  tf.wordWrap = /\s/.test(text.trim());
  tf.verticalAlignment = opts.valign ?? "Middle";
  tf.textRange.paragraphFormat.horizontalAlignment = opts.align ?? "Center";
  Object.assign(tf.textRange.font, {
    name: opts.font ?? THEME_FONT,
    size: opts.size,
    color: opts.color,
    bold: opts.bold ?? false,
  });
  return tb;
}
