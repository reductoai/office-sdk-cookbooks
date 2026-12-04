import { useSyncExternalStore } from "react";

export type Route = { page: "home" } | { page: "file"; id: string };

function parse(hash: string): Route {
  const match = /^#\/file\/([\w-]+)/.exec(hash);
  return match ? { page: "file", id: match[1]! } : { page: "home" };
}

let last = { hash: "\0", route: parse("") };

function read(): Route {
  if (last.hash !== location.hash) last = { hash: location.hash, route: parse(location.hash) };
  return last.route;
}

export function useRoute(): Route {
  return useSyncExternalStore((notify) => {
    addEventListener("hashchange", notify);
    return () => removeEventListener("hashchange", notify);
  }, read);
}

export const hrefOf = (route: Route): string =>
  route.page === "home" ? "#/" : `#/file/${route.id}`;

export function go(route: Route): void {
  location.hash = hrefOf(route);
}
