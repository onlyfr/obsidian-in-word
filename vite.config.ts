import { defineConfig } from "vitest/config";

export default defineConfig({
  define:{__APP_BUILD__:JSON.stringify(process.env.GITHUB_SHA?.slice(0,8)??'local')},
  root: "src/taskpane",
  base: "./",
  build: { outDir: "../../dist-native", emptyOutDir: true },
  test: { root: ".", include: ["tests/**/*.test.ts"], environment: "jsdom" },
});
