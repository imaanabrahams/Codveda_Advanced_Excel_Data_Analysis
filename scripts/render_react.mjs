import { writeFile } from "node:fs/promises";
import { createServer } from "vite";
import React from "react";
import { renderToStaticMarkup } from "react-dom/server";

const out = process.argv[2];
if (!out) {
  console.error("Usage: node scripts/render_react.mjs <output-file>");
  process.exit(1);
}

const server = await createServer({
  root: "web",
  server: { middlewareMode: true },
  appType: "custom",
  logLevel: "error",
});
try {
  const { default: App } = await server.ssrLoadModule("/src/App.jsx");
  const html = "<!DOCTYPE html><html><body>" + renderToStaticMarkup(React.createElement(App)) + "</body></html>";
  await writeFile(out, html, "utf-8");
} finally {
  await server.close();
}
