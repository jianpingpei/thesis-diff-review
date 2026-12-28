import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = await fs.realpath(fileURLToPath(new URL("../", import.meta.url)));
const output = path.join(root, "dist", "thesis-diff-review");
const plugin = JSON.parse(await fs.readFile(path.join(root, "plugin.json"), "utf8"));

// Codex copies the whole plugin directory, so discard stale files from previous builds.
await fs.mkdir(output, { recursive: true });
if ((await fs.realpath(output)) !== output) {
  throw new Error(`Unexpected plugin output path: ${output}`);
}
await fs.rm(output, { recursive: true });
await fs.mkdir(path.join(output, ".codex-plugin"), { recursive: true });
for (const file of [
  "dist/server.cjs",
  "dist/app.html",
  "assets/icon.png",
  "python/docx_diff_engine.py",
  "skills",
  "requirements.txt",
  "LICENSE",
]) {
  await fs.cp(path.join(root, file), path.join(output, file), { recursive: true });
}

async function writeJson(file, data) {
  await fs.writeFile(path.join(output, file), JSON.stringify(data, null, 2) + "\n");
}

await writeJson(".codex-plugin/plugin.json", {
  name: plugin.name,
  version: plugin.version,
  description: plugin.description,
  author: plugin.author,
  homepage: plugin.homepage,
  repository: plugin.repository,
  license: "MIT",
  skills: "./skills/",
  mcpServers: "./.mcp.json",
  interface: {
    displayName: plugin.displayName,
    shortDescription: "审阅 Word 论文的文字、格式、公式、表格和插图，直接重写段落",
    logo: "./assets/icon.png",
    composerIcon: "./assets/icon.png",
    defaultPrompt: plugin.suggestedPrompts,
  },
});

await writeJson(".mcp.json", {
  mcpServers: {
    review: { command: "node", args: ["./dist/server.cjs", "--codex"], cwd: "." },
  },
});
console.log(`Built Codex plugin at ${output}`);
