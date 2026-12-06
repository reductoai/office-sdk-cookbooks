// Sets REDUCTO_API_KEY from ~/.reducto/config.yaml; import it before anything that loads @reductoai/pptx.
import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

if (!process.env.REDUCTO_API_KEY) {
  const config = join(homedir(), ".reducto", "config.yaml");
  const key =
    existsSync(config) && /^api_key:\s*["']?([^"'\s]+)/m.exec(readFileSync(config, "utf8"));
  if (key) process.env.REDUCTO_API_KEY = key[1];
}
