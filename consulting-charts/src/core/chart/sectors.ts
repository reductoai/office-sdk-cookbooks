import { radians } from "./geom.ts";

/** Shared by placement and SVG. The caller has already chosen the drawing order. */
export function sectors<T extends { value: number }>(slices: T[], rotation: number) {
  const total = slices.reduce((sum, s) => sum + s.value, 0) || 1;
  let angle = radians(rotation);
  return slices.map((data) => {
    const startAngle = angle;
    const share = data.value / total;
    angle += share * 2 * Math.PI;
    return { data, startAngle, endAngle: angle, share };
  });
}
