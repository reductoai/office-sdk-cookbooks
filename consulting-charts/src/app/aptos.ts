/**
 * Aptos (the Office default since 2023) on top of the portable fonts. The portable profile has no Aptos, so
 * without these files Aptos text falls back to a face with different advances and wraps differently.
 * The .ttf files live in fonts/ and are emitted to /fonts next to the portable ones.
 */
type Table = { families: Record<string, Partial<Record<string, string>>>; files: Record<string, string> };

const FAMILIES = { aptos: "Aptos", "aptos display": "AptosDisplay", "aptos narrow": "AptosNarrow" };
const FACES = { regular: "Regular", bold: "Bold", italic: "Italic", boldItalic: "BoldItalic" };

/** `table` with the Aptos families added; face ids are the file names under /fonts. */
export function withAptos<T extends Table>(table: T): T {
  const families = { ...table.families };
  const files = { ...table.files };
  for (const [family, stem] of Object.entries(FAMILIES)) {
    const faces: Record<string, string> = {};
    for (const [key, suffix] of Object.entries(FACES)) {
      const file = `${stem}-${suffix}.ttf`;
      faces[key] = file;
      files[file] = file;
    }
    families[family] = faces;
  }
  return { ...table, families, files };
}

type UrlFor = (file: string) => string;

/** A face provider for the portable fonts plus Aptos, from a package's own provider factories. */
export function aptosFaces<T extends Table, P>(
  portable: (urlFor: UrlFor) => { table(): Promise<T> },
  tableProvider: (source: () => Promise<T>, urlFor: UrlFor) => P,
): P {
  const urlFor = (file: string) => `/fonts/${file}`;
  const base = portable(urlFor);
  return tableProvider(async () => withAptos(await base.table()), urlFor);
}
