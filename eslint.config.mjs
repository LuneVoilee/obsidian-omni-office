import globals from "globals";
import { globalIgnores, defineConfig } from "eslint/config";
import obsidianmd from "eslint-plugin-obsidianmd";

export default defineConfig(
  globalIgnores([
    "node_modules",
    ".obsidian",
    "vendor",
    "scripts",
    "tests",
    "main.js",
    "styles.css",
    "esbuild.config.mjs",
    "eslint.config.mjs",
  ]),
  {
    languageOptions: {
      globals: { ...globals.browser },
      parserOptions: {
        project: "./tsconfig.json",
        tsconfigRootDir: import.meta.dirname,
      },
    },
  },
  ...obsidianmd.configs.recommended,
  {
    files: ["src/**/*.ts"],
    rules: {
      "obsidianmd/no-static-styles-assignment": "error",
    },
  },
);
