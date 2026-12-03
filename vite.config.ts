import { defineConfig } from "vitest/config";
import { readFileSync, existsSync } from "node:fs";

// Office add-ins must be served over HTTPS. Provide local dev certs at certs/ (see README).
const https =
  existsSync("certs/localhost.key") && existsSync("certs/localhost.crt")
    ? { key: readFileSync("certs/localhost.key"), cert: readFileSync("certs/localhost.crt") }
    : undefined;

export default defineConfig(({ mode }) => ({
  plugins: mode === "word-native" ? [{name:"native-editor-entry",transformIndexHtml(html: string) {
    return html.replace('<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>','<meta name="oiw-native-pane" content="1">');
  }}] : [],
  define:{__APP_BUILD__:JSON.stringify(process.env.GITHUB_SHA?.slice(0,8)??'local')},
  root: "src/taskpane",
  base: "./",
  build: { outDir: mode === "word-native" ? "../../dist-native" : "../../dist", emptyOutDir: true },
  server: { port: 3000, https },
  test: { root: ".", include: ["tests/**/*.test.ts"], environment: "jsdom" },
}));
