const matrix = () => ({
  widthPt: 620,
  heightPt: 320,
  columns: ["Q1", "Q2", "Q3", "Q4"],
  rows: [
    { label: "East", values: [12, 17, 19, 24] },
    { label: "West", values: [20, 16, 21, 16] },
    { label: "North", values: [15, 13, 14, 20] },
  ],
});
export const DEFAULT_HEATMAP = matrix();
export const DEFAULT_BUMP = matrix();
export const DEFAULT_SMALL_MULTIPLES = matrix();
export const DEFAULT_BOX_PLOT = {
  widthPt: 620,
  heightPt: 320,
  rows: [
    { label: "East", values: [4, 6, 7, 8, 9, 10, 19] },
    { label: "West", values: [2, 3, 5, 6, 9, 12, 14] },
  ],
};
export const DEFAULT_FUNNEL = {
  widthPt: 620,
  heightPt: 320,
  items: [
    { label: "Leads", value: 500 },
    { label: "Trials", value: 260 },
    { label: "Orders", value: 120 },
  ],
};
export const DEFAULT_TREEMAP = {
  widthPt: 620,
  heightPt: 320,
  items: [
    { label: "East", value: 40 },
    { label: "West", value: 34 },
    { label: "North", value: 26 },
  ],
};
