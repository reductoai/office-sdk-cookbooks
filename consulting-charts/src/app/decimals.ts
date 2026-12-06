/** The decimals picker: automatic (the most precise value's, at most 2) or a fixed count. */
export const DECIMALS = [
  { value: "", label: "Auto" },
  { value: "0", label: "0" },
  { value: "1", label: "1" },
  { value: "2", label: "2" },
  { value: "3", label: "3" },
];

/** A state's decimals as a picker value. */
export const decimalsValue = (d: number | undefined) => (d === undefined ? "" : String(d));
