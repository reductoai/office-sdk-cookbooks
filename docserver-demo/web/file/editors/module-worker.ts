/**
 * A module worker via a same-origin blob that imports the bundle (needs CORS), so a cross-origin page can start
 * it. The import is dynamic: hosts keep worker-src to blob:, while script-src lists the bundle's origin.
 */
export function spawnModuleWorker(href: string, name?: string): Worker {
  const url = new URL(href, import.meta.url);
  const options: WorkerOptions = name ? { type: "module", name } : { type: "module" };
  if (url.origin === location.origin) return new Worker(url, options);
  const shim = new Blob([moduleShim(url.href)], { type: "text/javascript" });
  return new Worker(URL.createObjectURL(shim), options);
}

/** Holds messages that arrive before the module has set its handler, then replays them. */
function moduleShim(href: string): string {
  return `const held = [];
const hold = (e) => held.push(e);
addEventListener("message", hold);
import(${JSON.stringify(href)}).then(
  () => {
    removeEventListener("message", hold);
    for (const e of held) dispatchEvent(new MessageEvent("message", { data: e.data, ports: [...e.ports] }));
  },
  (e) => setTimeout(() => { throw e; }),
);
`;
}
