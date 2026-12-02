import { copyFileSync, mkdirSync } from "fs";
import { resolve } from "path";

const root = process.cwd();
const dist = resolve(root, "dist");
mkdirSync(dist, { recursive: true });
copyFileSync(resolve(root, "manifest.json"), resolve(dist, "manifest.json"));
console.log("[pixso-io] Copied manifest.json -> dist/manifest.json");
