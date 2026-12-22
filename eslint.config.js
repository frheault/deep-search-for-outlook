"use strict";
const browser = ["window", "document", "navigator", "location", "self", "chrome", "console", "crypto", "URL", "URLSearchParams", "Blob",
  "setTimeout", "clearTimeout", "setInterval", "clearInterval", "requestAnimationFrame", "queueMicrotask", "performance", "matchMedia",
  "getComputedStyle", "parent", "CSS", "Event", "KeyboardEvent", "MouseEvent", "PointerEvent", "HTMLInputElement", "ShadowRoot",
  "MutationObserver", "PerformanceObserver", "TextEncoder", "TextDecoder", "btoa", "atob", "importScripts", "globalThis",
  "DeepSearch", "DeepSearchForm", "DeepScore", "DSShared", "DSTheme", "DSIcons", "DSReportRender"];
const node = ["require", "module", "process", "__dirname", "__filename", "console", "Buffer", "setTimeout", "clearTimeout", "globalThis"];
const globals = (names) => Object.fromEntries(names.map((n) => [n, "readonly"]));
const rules = {
  "no-undef": "error", "no-unused-vars": ["error", { args: "none", caughtErrors: "none" }], "no-redeclare": "error",
  "no-dupe-keys": "error", "no-dupe-else-if": "error", "no-unreachable": "error", "no-constant-condition": "error",
  "no-constant-binary-expression": "error", "no-unsafe-finally": "error", "no-self-assign": "error", "no-fallthrough": "error",
  "no-cond-assign": ["error", "except-parens"], "no-implicit-globals": "off", "use-isnan": "error", "valid-typeof": "error",
  "no-empty": ["error", { allowEmptyCatch: false }], "eqeqeq": ["error", "always", { null: "ignore" }], "no-var": "error"
};
module.exports = [
  { ignores: ["dist/**", "node_modules/**", ".agents/**", "extension/dict.js"] },
  { files: ["extension/*.js"], languageOptions: { ecmaVersion: 2022, sourceType: "script", globals: globals(browser.concat("module", "require")) }, rules },
  { files: ["scripts/**/*.js", "eslint.config.js"], languageOptions: { ecmaVersion: 2022, sourceType: "commonjs", globals: globals(node.concat(browser, "startJob")) }, rules },
  { files: ["tests/*.js"], languageOptions: { ecmaVersion: 2022, sourceType: "commonjs", globals: globals(node.concat(browser)) },
    rules: Object.assign({}, rules, { "no-undef": "off" }) } // code sent into pages uses their globals
];
