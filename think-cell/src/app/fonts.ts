import { portableFaceProvider, tableFaceProvider, type FaceTable } from "@reductoai/pptx/browser";
import { withAptos } from "./aptos.ts";

/** The dev server's Office font mirror (real Wingdings, Calibri…), else the portable profile plus Aptos. */
export function officeFaces() {
  const portable = portableFaceProvider((file) => `/fonts/${file}`);
  const table = async (): Promise<FaceTable> => {
    try {
      const res = await fetch("/mirror/font-table.json");
      if (res.ok) return (await res.json()) as FaceTable;
    } catch {}
    return withAptos(await portable.table());
  };
  return tableFaceProvider(table, (file) =>
    file.startsWith("fonts/") ? `/mirror/${file}` : `/fonts/${file}`,
  );
}
