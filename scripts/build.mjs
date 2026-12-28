import esbuild from "esbuild";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const distDir = path.join(rootDir, "dist");

await fs.mkdir(distDir, { recursive: true });

// 1. Bundle MCP server to CJS
await esbuild.build({
  entryPoints: [path.join(rootDir, "src", "server.ts")],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "cjs",
  outfile: path.join(distDir, "server.cjs"),
  sourcemap: false,
  logLevel: "info",
});

// 2. Bundle frontend UI JS
const uiResult = await esbuild.build({
  entryPoints: [path.join(rootDir, "src", "ui", "app.ts")],
  bundle: true,
  platform: "browser",
  target: ["es2020"],
  format: "iife",
  minify: true,
  write: false,
  logLevel: "info",
});

const bundledJs = uiResult.outputFiles[0].text;
const css = await fs.readFile(path.join(rootDir, "src", "ui", "styles.css"), "utf-8");
const template = await fs.readFile(path.join(rootDir, "src", "ui", "index.html"), "utf-8");

// Inline KaTeX CSS with base64-encoded woff2 fonts only (drop woff/ttf fallbacks)
const katexDistDir = path.join(rootDir, "node_modules", "katex", "dist");
const katexRawCss = await fs.readFile(path.join(katexDistDir, "katex.min.css"), "utf-8");
const fontBase64Cache = new Map();
const katexInlinedCss = await (async () => {
  const srcRegex = /src:url\(fonts\/([^)]+\.woff2)\)\s*format\("woff2"\)(?:,url\(fonts\/[^)]+\)\s*format\("[^"]+"\))*/g;
  let result = "";
  let lastIndex = 0;
  let match;
  while ((match = srcRegex.exec(katexRawCss)) !== null) {
    result += katexRawCss.slice(lastIndex, match.index);
    const fontFile = match[1];
    let b64 = fontBase64Cache.get(fontFile);
    if (!b64) {
      const buf = await fs.readFile(path.join(katexDistDir, "fonts", fontFile));
      b64 = buf.toString("base64");
      fontBase64Cache.set(fontFile, b64);
    }
    result += `src:url(data:font/woff2;base64,${b64}) format("woff2")`;
    lastIndex = srcRegex.lastIndex;
  }
  result += katexRawCss.slice(lastIndex);
  return result;
})();

if (katexInlinedCss.includes("url(fonts/")) {
  throw new Error("Unresolved url(fonts/...) left in inlined KaTeX CSS");
}

const icon = await fs.readFile(path.join(rootDir, "assets", "icon.png"), "base64");
const inlinedHtml = template
  .replace("ICON_DATA_URI", "data:image/png;base64," + icon)
  .replace("<!-- INLINE_CSS -->", () => `<style>\n${katexInlinedCss}\n${css}\n</style>`)
  .replace("<!-- INLINE_JS -->", () => `<script>\n${bundledJs}\n</script>`);

if (/https?:\/\/.*?(?:<script|<link|url\()/i.test(inlinedHtml)) {
  const bad = inlinedHtml.match(/<(?:script|link)[^>]+(?:src|href)=["']https?:\/\/[^"']+["']/gi);
  if (bad && bad.length > 0) {
    throw new Error(`External asset tags found in dist/app.html: ${bad.join(", ")}`);
  }
}

const outHtmlPath = path.join(distDir, "app.html");
await fs.writeFile(outHtmlPath, inlinedHtml, "utf-8");

const stat = await fs.stat(outHtmlPath);
const kb = (stat.size / 1024).toFixed(1);
console.log(`Built dist/app.html (${kb} KB, ${fontBase64Cache.size} inlined woff2 fonts)`);
if (stat.size > 3 * 1024 * 1024) {
  throw new Error(`dist/app.html exceeds 3 MiB (${stat.size} bytes)`);
}
