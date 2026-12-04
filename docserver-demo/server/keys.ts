import { generateKeyPairSync } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";

/** The ES256 pair this app signs docserver tokens with; the docserver reads only `public.pem`. */
export function ensureKeys(dir: string): { privatePem: string; publicPem: string } {
  const privatePath = join(dir, "private.pem");
  const publicPath = join(dir, "public.pem");
  if (existsSync(privatePath) && existsSync(publicPath)) {
    return { privatePem: readFileSync(privatePath, "utf8"), publicPem: readFileSync(publicPath, "utf8") };
  }
  mkdirSync(dir, { recursive: true });
  const { privateKey, publicKey } = generateKeyPairSync("ec", { namedCurve: "prime256v1" });
  const privatePem = privateKey.export({ type: "pkcs8", format: "pem" }).toString();
  const publicPem = publicKey.export({ type: "spki", format: "pem" }).toString();
  writeFileSync(privatePath, privatePem, { mode: 0o600 });
  writeFileSync(publicPath, publicPem, { mode: 0o644 });
  return { privatePem, publicPem };
}

if (import.meta.main) {
  const dir = process.argv[2] ?? process.env.KEYS_DIR ?? "./data/keys";
  ensureKeys(dir);
  console.log(`keys ready in ${dir}`);
}
