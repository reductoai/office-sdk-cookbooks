import { createSubscriber } from "svelte/reactivity";

type Subscribe = (changed: () => void) => () => void;

/**
 * A view of an editor model that Svelte tracks: reading any field through it subscribes the reader
 * to the model's own change signal. Methods and accessors run against the model itself.
 */
export function observed<T extends object>(target: T, subscribe: Subscribe): T {
  const track = createSubscriber((update) => subscribe(update));
  return new Proxy(target, {
    get(object, key) {
      track();
      const value = Reflect.get(object, key, object);
      return typeof value === "function" ? value.bind(object) : value;
    },
    set(object, key, value) {
      return Reflect.set(object, key, value, object);
    },
  });
}
