// The benchmark generators of the RADIAL-LNS research (sclp-autoresearch, benchmarks.hpp) and a validity check.
import { type PointLabel, placePoints } from "../../src/core/chart/point-labels.ts";
import { type Rect, contains, discMeetsRect, rectAt, rectsMeet, segmentMeetsDisc, segmentMeetsRect, segmentsCross } from "../../src/core/chart/geom.ts";

/** splitmix64, as the C++ generators use. */
function rng(seed: bigint) {
  let s = seed & 0xffffffffffffffffn;
  const next = () => {
    s = (s + 0x9e3779b97f4a7c15n) & 0xffffffffffffffffn;
    let z = s;
    z = ((z ^ (z >> 30n)) * 0xbf58476d1ce4e5b9n) & 0xffffffffffffffffn;
    z = ((z ^ (z >> 27n)) * 0x94d049bb133111ebn) & 0xffffffffffffffffn;
    return z ^ (z >> 31n);
  };
  const u01 = () => Number(next() >> 11n) / 9007199254740992;
  const uniform = (lo: number, hi: number) => lo + (hi - lo) * u01();
  const normal = (mean: number, sd: number) => {
    const u1 = Math.max(1e-12, u01());
    const u2 = u01();
    return mean + sd * Math.sqrt(-2 * Math.log(u1)) * Math.cos(2 * Math.PI * u2);
  };
  return { next, u01, uniform, normal };
}

export type Instance = { frame: Rect; labels: PointLabel[] };

function points(W: number, H: number, n: number, r: ReturnType<typeof rng>, draw: () => [number, number], size: () => [number, number]): Instance {
  const labels: PointLabel[] = [];
  for (let tries = 0; labels.length < n && tries < n * 500; tries++) {
    const [x, y] = draw();
    if (x < 12 || x > W - 12 || y < 12 || y > H - 12) continue;
    if (labels.some((q) => Math.abs(x - q.at.x) < 4.6 && Math.abs(y - q.at.y) < 4.6)) continue;
    const [width, height] = size();
    labels.push({ at: { x, y, r: 2 }, width, height });
  }
  void r;
  return { frame: rectAt(0, 0, W, H), labels };
}

export const dense = (n: number, seed: number): Instance => {
  const r = rng(BigInt(seed) * 1000003n + BigInt(n) * 9176n + 17n);
  return points(480, 340, n, r, () => [r.normal(240, 76), r.normal(170, 54)], () => [34 + r.uniform(-5, 8), 12]);
};

const clusters = [
  [140, 110, 28, 22],
  [310, 145, 34, 25],
  [220, 235, 30, 20],
  [390, 240, 24, 22],
] as const;
export const multicluster = (n: number, seed: number): Instance => {
  const r = rng(BigInt(seed) * 3000017n + BigInt(n) * 6151n + 43n);
  return points(
    520,
    340,
    n,
    r,
    () => {
      if (r.u01() < 0.15) return [r.uniform(20, 500), r.uniform(20, 320)];
      const c = clusters[Number(r.next() % 4n)]!;
      return [r.normal(c[0], c[2]), r.normal(c[1], c[3])];
    },
    () => [r.uniform(28, 74), r.u01() < 0.28 ? 20 : 12],
  );
};

/** Problems with a solution: boxes over boxes, markers or leaders, crossing leaders, boxes outside the frame. */
export function violations({ frame, labels }: Instance, out: ReturnType<typeof placePoints>): string[] {
  const bad: string[] = [];
  const shrink = (b: Rect): Rect => ({ left: b.left + 1e-6, top: b.top + 1e-6, width: b.width - 2e-6, height: b.height - 2e-6 });
  out.forEach((p, i) => {
    if (!p) return;
    const box = shrink(p.box);
    if (!contains(frame, p.box)) bad.push(`${i} outside`);
    labels.forEach((l, k) => {
      if (discMeetsRect({ ...l.at, r: l.at.r - 1e-6 }, box)) bad.push(`${i} over marker ${k}`);
      if (k !== i && p.leader && segmentMeetsDisc(p.leader, { ...l.at, r: l.at.r - 1e-6 })) bad.push(`leader ${i} over marker ${k}`);
    });
    out.forEach((q, k) => {
      if (!q || k === i) return;
      if (k > i && rectsMeet(box, shrink(q.box))) bad.push(`${i} over ${k}`);
      if (q.leader && segmentMeetsRect(q.leader, box)) bad.push(`leader ${k} over ${i}`);
      if (k > i && p.leader && q.leader && segmentsCross(p.leader, q.leader)) bad.push(`leaders ${i} ${k} cross`);
    });
  });
  return bad;
}

