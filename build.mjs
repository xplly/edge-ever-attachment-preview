import { build } from "esbuild";
import { statSync } from "node:fs";

const result = await build({
  entryPoints: ["src/main.js"],
  bundle: true,
  format: "esm",
  platform: "browser",
  target: ["chrome100", "firefox100", "safari15", "edge100"],
  outfile: "main.js",
  minify: true,
  legalComments: "none",
  loader: { ".css": "text" },
  define: { "process.env.NODE_ENV": '"production"' },
  metafile: true,
  logLevel: "info",
});

const size = statSync("main.js").size;
console.log(`\nmain.js 体积: ${(size / 1024 / 1024).toFixed(2)} MB (${size} bytes)`);
if (size > 5 * 1024 * 1024) {
  console.error("超过 5MB 上限！需要裁剪依赖。");
  process.exit(1);
}
