#!/usr/bin/env node
/*
 * Runs test/index.html in a headless Chrome or Edge and reports the result.
 * No dependency: it uses a browser that is already on the machine. (The
 * editor needs a real one: contenteditable, selection and execCommand.)
 *
 *   node test/run.js            run the tests
 *   node test/run.js --record   rewrite test/expected.js from what the cleaner
 *                               produces now (read the diff before keeping it)
 *
 * CHROME_PATH names the browser when it is not in a usual place.
 * CHROME_FLAGS adds flags, for example "--no-sandbox" inside a container.
 */
"use strict";

const { execFileSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { pathToFileURL } = require("url");

const root = path.resolve(__dirname, "..");
const recording = process.argv.includes("--record");

function findBrowser() {
  if (process.env.CHROME_PATH) return process.env.CHROME_PATH;

  const env = process.env;
  let candidates;
  if (process.platform === "win32") {
    candidates = [
      [env.PROGRAMFILES, "Google/Chrome/Application/chrome.exe"],
      [env["PROGRAMFILES(X86)"], "Google/Chrome/Application/chrome.exe"],
      [env.LOCALAPPDATA, "Google/Chrome/Application/chrome.exe"],
      [env["PROGRAMFILES(X86)"], "Microsoft/Edge/Application/msedge.exe"],
      [env.PROGRAMFILES, "Microsoft/Edge/Application/msedge.exe"],
    ].filter((p) => p[0]).map((p) => path.join(p[0], p[1]));
  } else if (process.platform === "darwin") {
    candidates = [
      "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
      "/Applications/Chromium.app/Contents/MacOS/Chromium",
      "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    ];
  } else {
    candidates = [
      "/usr/bin/google-chrome",
      "/usr/bin/google-chrome-stable",
      "/usr/bin/chromium",
      "/usr/bin/chromium-browser",
      "/snap/bin/chromium",
      "/usr/bin/microsoft-edge",
    ];
  }
  return candidates.find((p) => fs.existsSync(p)) || null;
}

function decode(html) {
  return html.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
}

/** Open the test page headless and return its DOM once the page has finished. */
function runPage(browser, query) {
  const profile = fs.mkdtempSync(path.join(os.tmpdir(), "wpe-test-"));
  const url = pathToFileURL(path.join(__dirname, "index.html")).href + query;
  const flags = [
    "--headless=new",
    "--disable-gpu",
    "--no-first-run",
    "--no-default-browser-check",
    "--user-data-dir=" + profile,
    "--virtual-time-budget=20000",
    "--dump-dom",
  ].concat((process.env.CHROME_FLAGS || "").split(/\s+/).filter(Boolean), [url]);

  try {
    return execFileSync(browser, flags, {
      encoding: "utf8",
      maxBuffer: 64 * 1024 * 1024,
      timeout: 120000,
      stdio: ["ignore", "pipe", "ignore"],
    });
  } finally {
    try { fs.rmSync(profile, { recursive: true, force: true }); } catch (e) { /* the browser may still hold it */ }
  }
}

// 1. Importing the modules must touch no DOM: a server render or a bundler
//    loads them where there is no window.
let failed = 0;
try {
  const cleaner = require(path.join(root, "word-cleaner.js"));
  const Editor = require(path.join(root, "editor.js"));
  if (typeof cleaner.clean !== "function" || typeof Editor !== "function" || Editor.WordCleaner !== cleaner) {
    throw new Error("unexpected exports");
  }
  console.log("ok - both modules load in Node, where there is no DOM");
} catch (e) {
  failed++;
  console.log("not ok - both modules load in Node, where there is no DOM\n    " + e.message);
}

// 2. Everything else needs a browser.
const browser = findBrowser();
if (!browser || !fs.existsSync(browser)) {
  console.error(
    "\nNo Chrome, Chromium or Edge found" + (browser ? " at " + browser : "") + ".\n" +
    "Set CHROME_PATH to the browser's program, or open test/index.html in any browser."
  );
  process.exit(1);
}

const dom = runPage(browser, recording ? "?record" : "");
const done = /<html[^>]*\sdata-done="([a-z]+)"/.exec(dom);
const report = /<pre id="report">([\s\S]*?)<\/pre>/.exec(dom);

if (!done || !report) {
  console.error("\nThe test page did not finish. Open test/index.html in a browser to see why.");
  process.exit(1);
}

if (recording) {
  const file = path.join(__dirname, "expected.js");
  fs.writeFileSync(file, decode(report[1]));
  console.log("wrote " + path.relative(root, file) + ": read its diff before keeping it");
  process.exit(failed ? 1 : 0);
}

const lines = decode(report[1]).trimEnd();
console.log(lines);
const total = (lines.match(/^(not )?ok - /gm) || []).length + 1;
failed += (lines.match(/^not ok - /gm) || []).length;
console.log("\n" + (failed ? "FAIL: " + failed + " of " + total + " tests failed" : "PASS: " + total + " tests"));
process.exit(failed ? 1 : 0);
