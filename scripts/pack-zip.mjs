import { readFileSync, writeFileSync } from "fs";
import { resolve } from "path";
import JSZip from "jszip";

const root = process.cwd();
const pkg = JSON.parse(readFileSync(resolve(root, "package.json"), "utf8"));
const dist = resolve(root, "dist");

const zip = new JSZip();
for (const file of ["manifest.json", "code.js", "ui.html"]) {
  zip.file(file, readFileSync(resolve(dist, file)));
}

const buf = await zip.generateAsync({
  type: "nodebuffer",
  compression: "DEFLATE",
  compressionOptions: { level: 9 },
});

const outName = `pixso-io-v${pkg.version}.zip`;
const outPath = resolve(dist, outName);
writeFileSync(outPath, buf);
console.log(`[pixso-io] Packed ${outPath} (${(buf.length / 1024).toFixed(1)} KB)`);
