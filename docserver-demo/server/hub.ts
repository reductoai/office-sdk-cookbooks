import { Context, Effect, Layer } from "effect";
import type { LiveExecRun, LiveServerMessage } from "../shared/protocol.ts";

type Listener = (message: LiveServerMessage) => void;

/** Fans the server's own news about a file (versions, activity, agent runs, new documents) out to its tabs. */
const make = Effect.sync(() => {
  const listeners = new Map<string, Set<Listener>>();
  /** The agent calls in flight per file, so a tab that joins mid-run shows them. */
  const runs = new Map<string, Map<string, LiveExecRun>>();

  const track = (id: string, message: LiveServerMessage) => {
    if (message.type === "exec_start") {
      const { type: _type, ...run } = message;
      runs.set(id, (runs.get(id) ?? new Map()).set(run.id, run));
    } else if (message.type === "exec_end") {
      const set = runs.get(id);
      set?.delete(message.id);
      if (set?.size === 0) runs.delete(id);
    }
  };

  const publish = (id: string, message: LiveServerMessage) =>
    Effect.sync(() => {
      track(id, message);
      for (const listener of listeners.get(id) ?? []) listener(message);
    });

  const running = (id: string): LiveExecRun[] => [...(runs.get(id)?.values() ?? [])];

  const subscribe = (id: string, listener: Listener) =>
    Effect.acquireRelease(
      Effect.sync(() => {
        const set = listeners.get(id) ?? new Set<Listener>();
        set.add(listener);
        listeners.set(id, set);
      }),
      () =>
        Effect.sync(() => {
          const set = listeners.get(id);
          set?.delete(listener);
          if (set?.size === 0) listeners.delete(id);
        }),
    );

  return { publish, subscribe, running };
});

export class Hub extends Context.Service<Hub, Effect.Success<typeof make>>()("office/Hub") {
  static readonly layer = Layer.effect(Hub, make);
}
