import { Context, Effect, Layer, Semaphore } from "effect";
import { HttpError } from "./errors.ts";

type Converter = (bytes: Uint8Array) => Promise<Uint8Array>;
type PdfKind = "docx" | "pptx";

const loaders: Record<PdfKind, () => Promise<Converter>> = {
  docx: async () => {
    const node = await import("@reductoai/docx/node");
    node.registerPortableFonts();
    return async (bytes) => {
      const doc = await node.WordDocument.fromBytes(bytes);
      try {
        return await doc.toPdf();
      } finally {
        await doc.dispose();
      }
    };
  },
  pptx: async () => {
    const node = await import("@reductoai/pptx/node");
    node.registerPortableFonts();
    return async (bytes) => (await node.PowerPointPresentation.fromBytes(bytes)).toPdf();
  },
};

/** Word and PowerPoint to PDF on this server, with the portable Office-metric fonts; one at a time. */
const make = Effect.gen(function* () {
  const lock = yield* Semaphore.make(1);
  const converters = new Map<PdfKind, Promise<Converter>>();
  const load = (kind: PdfKind) => {
    let converter = converters.get(kind);
    if (!converter) converters.set(kind, (converter = loaders[kind]()));
    return converter;
  };

  const render = (kind: PdfKind, bytes: Uint8Array) =>
    lock.withPermits(1)(
      Effect.tryPromise({
        try: async () => (await load(kind))(bytes),
        catch: (cause) => new HttpError({ status: 500, message: `PDF export failed: ${String(cause)}` }),
      }),
    );

  return { render };
});

export class Pdf extends Context.Service<Pdf, Effect.Success<typeof make>>()("office/Pdf") {
  static readonly layer = Layer.effect(Pdf, make);
}
