import { useEffect, useEffectEvent, useLayoutEffect, useRef, useState } from "react";
import { writeFile, writeThumb } from "./store.ts";

export type SaveStatus = "saved" | "pending" | "saving" | "failed";

/** What an editor gives autosave: the file's bytes now, and a picture of it for the home page. */
export type SaveSource = {
  save: () => Promise<Uint8Array | null>;
  thumbnail: () => Promise<Blob | null>;
};

const DEBOUNCE_MS = 800;
const THUMB_DELAY_MS = 1200;

/**
 * Counts content changes. The first `signal` seen while `active` is the baseline, so opening is no edit;
 * each later change bumps the count when `counts` holds.
 */
export function useEditCount(signal: unknown, active: boolean, counts = true): number {
  const [seen, setSeen] = useState<{ value: unknown } | null>(null);
  const [count, setCount] = useState(0);
  if (active && seen?.value !== signal) {
    setSeen({ value: signal });
    if (seen && counts) setCount(count + 1);
  }
  return count;
}

/**
 * Writes the file to IndexedDB a moment after the last edit, and at once when the page hides or the file
 * closes. `edits` is any counter that grows with each content change.
 */
export function useAutosave(
  id: string,
  source: SaveSource | null,
  edits: number,
  hasThumb: boolean,
): { status: SaveStatus; flush: () => Promise<void> } {
  const [saved, setSaved] = useState(0);
  const [phase, setPhase] = useState<"idle" | "saving" | "failed">("idle");
  const queued = useRef(0);
  const writes = useRef(Promise.resolve());

  function flush(): Promise<void> {
    if (!source || edits <= queued.current) return writes.current;
    const target = edits;
    queued.current = target;
    setPhase("saving");
    writes.current = writes.current
      .then(async () => {
        const bytes = await source.save();
        if (!bytes) throw new Error("The editor gave no bytes");
        await writeFile(id, bytes, await source.thumbnail().catch(() => null));
      })
      .then(
        () => {
          setSaved((n) => Math.max(n, target));
          setPhase("idle");
        },
        () => {
          queued.current = Math.min(queued.current, target - 1);
          setPhase("failed");
        },
      );
    return writes.current;
  }

  const flushNow = useEffectEvent(() => void flush());
  const firstThumb = useEffectEvent(() => {
    if (hasThumb || !source) return;
    void source
      .thumbnail()
      .then((thumb) => thumb && writeThumb(id, thumb))
      .catch(() => undefined);
  });

  useEffect(() => {
    if (edits <= saved) return;
    const timer = setTimeout(() => flushNow(), DEBOUNCE_MS);
    return () => clearTimeout(timer);
  }, [edits, saved]);

  const ready = source !== null;
  useEffect(() => {
    if (!ready) return;
    const timer = setTimeout(() => firstThumb(), THUMB_DELAY_MS);
    return () => clearTimeout(timer);
  }, [ready]);

  useEffect(() => {
    const hide = (): void => {
      if (document.visibilityState === "hidden") flushNow();
    };
    const leave = (): void => flushNow();
    document.addEventListener("visibilitychange", hide);
    addEventListener("pagehide", leave);
    return () => {
      document.removeEventListener("visibilitychange", hide);
      removeEventListener("pagehide", leave);
    };
  }, []);

  // A layout cleanup runs before the editor's own teardown, while it can still save.
  useLayoutEffect(() => () => flushNow(), []);

  const status: SaveStatus =
    phase === "failed"
      ? "failed"
      : phase === "saving"
        ? "saving"
        : edits > saved
          ? "pending"
          : "saved";
  return { status, flush };
}
