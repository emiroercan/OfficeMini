import { defineConfig } from "vitest/config";

// Unit tests (npm test). They import the source modules directly; jsdom supplies DOMParser and
// friends. The compile-time flags match the desktop build. Nothing here ships: vite.config.ts,
// which builds the app, is not involved.
export default defineConfig({
  define: { __APP_VERSION__: JSON.stringify("test"), __BUILD_INFO__: JSON.stringify("test"), __WEB_BUILD__: "false" },
  test: { environment: "jsdom", include: ["tests/**/*.test.ts"], testTimeout: 20000 },
});
