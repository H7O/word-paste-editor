/*
 * A small test harness with no dependency. It runs in the page, in any
 * browser: open index.html, or run "npm test" for a headless run.
 */
(function () {
  "use strict";

  var tests = [];
  var cleanups = [];

  function test(name, fn) {
    tests.push({ name: name, fn: fn });
  }

  /** Run fn after the current test, whether it passed or failed. */
  function after(fn) {
    cleanups.push(fn);
  }

  var assert = {
    ok: function (value, message) {
      if (!value) throw new Error(message || "expected a true value, got " + JSON.stringify(value));
    },
    equal: function (actual, expected, message) {
      if (actual !== expected) {
        throw new Error(
          (message ? message + ": " : "") +
          "expected " + JSON.stringify(expected) + ", got " + JSON.stringify(actual)
        );
      }
    }
  };

  // ────────── Helpers for the editor's tests ──────────────────

  /**
   * A fresh element to edit in. It gets a wrapper of its own, because the
   * toolbar is inserted as the element's previous sibling. Removed after the
   * test.
   */
  function mount(html, attrs) {
    var wrap = document.createElement("div");
    var el = document.createElement("div");
    for (var name in attrs || {}) el.setAttribute(name, attrs[name]);
    el.innerHTML = html || "";
    wrap.appendChild(el);
    document.getElementById("stage").appendChild(wrap);
    after(function () { wrap.parentNode && wrap.parentNode.removeChild(wrap); });
    return el;
  }

  /** An editor that is destroyed after the test. */
  function make(el, options) {
    var editor = new WordPasteEditor(el, options);
    after(function () { editor.destroy(); });
    return editor;
  }

  function caretToEnd(el) {
    el.focus();
    var range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    var sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  function selectAll(el) {
    el.focus();
    var range = document.createRange();
    range.selectNodeContents(el);
    var sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  /** Type as a person does: the text arrives through the browser's own editing, and "input" fires. */
  function type(el, text) {
    caretToEnd(el);
    document.execCommand("insertText", false, text);
  }

  function transfer(data) {
    if (data instanceof DataTransfer) return data; // an ongoing drag's own data
    var dt = new DataTransfer();
    if (data.html) dt.setData("text/html", data.html);
    if (data.text) dt.setData("text/plain", data.text);
    return dt;
  }

  /** Paste { html, text } at the end of the element. Returns the event. */
  function paste(el, data) {
    caretToEnd(el);
    var ev = new ClipboardEvent("paste", { clipboardData: transfer(data), bubbles: true, cancelable: true });
    el.dispatchEvent(ev);
    return ev;
  }

  /** Drop { html, text } on the element. Returns the event. */
  function drop(el, data) {
    caretToEnd(el);
    var box = el.getBoundingClientRect();
    var ev = new DragEvent("drop", {
      dataTransfer: transfer(data), bubbles: true, cancelable: true,
      clientX: box.left + 5, clientY: box.top + 5
    });
    el.dispatchEvent(ev);
    return ev;
  }

  /** Press a key in the element. Returns the event: defaultPrevented tells whether the editor took it. */
  function key(el, name, init) {
    var options = { key: name, bubbles: true, cancelable: true };
    for (var k in init || {}) options[k] = init[k];
    var ev = new KeyboardEvent("keydown", options);
    el.dispatchEvent(ev);
    return ev;
  }

  /** Count the events of one type that reach the element. */
  function count(el, eventType) {
    var seen = { n: 0 };
    var listener = function () { seen.n++; };
    el.addEventListener(eventType, listener);
    after(function () { el.removeEventListener(eventType, listener); });
    return seen;
  }

  /** The text of an element with non-breaking spaces as plain spaces. */
  function text(el) {
    return el.textContent.replace(/\u00A0/g, " ");
  }

  // ────────── Running ─────────────────────────────────────────

  async function run() {
    var report = document.getElementById("report");
    var failed = 0;

    for (var i = 0; i < tests.length; i++) {
      var line;
      try {
        await tests[i].fn();
        line = "ok - " + tests[i].name;
      } catch (e) {
        failed++;
        line = "not ok - " + tests[i].name + "\n    " + String((e && e.message) || e).replace(/\n/g, "\n    ");
      }
      while (cleanups.length) {
        try { cleanups.pop()(); } catch (e) { /* a cleanup must not hide the result */ }
      }
      report.textContent += line + "\n";
    }

    var summary = failed
      ? "FAIL: " + failed + " of " + tests.length + " tests failed"
      : "PASS: " + tests.length + " tests";
    document.getElementById("summary").textContent = summary;
    document.title = summary;
    document.documentElement.setAttribute("data-done", failed ? "fail" : "pass");
  }

  /**
   * index.html?record: instead of testing, print a new expected.js made from
   * what the cleaner produces now. "npm run test:record" saves it.
   */
  function record() {
    var names = Object.keys(WPE_FIXTURES);
    var out = [
      "/*",
      " * What WordCleaner.clean must make of each fixture in fixtures.js, with the",
      " * default options. Recorded from the cleaner's own output and read through",
      " * by hand: this file is the contract for pasting from Word.",
      " *",
      " * After a change that is meant to alter the output, run \"npm run test:record\"",
      " * and read the diff of this file line by line before keeping it.",
      " */",
      "window.WPE_EXPECTED = {"
    ];
    names.forEach(function (name, n) {
      var lines = WordCleaner.clean(WPE_FIXTURES[name]).split("\n");
      out.push("  " + name + ": [");
      lines.forEach(function (l, i) {
        out.push("    " + JSON.stringify(l) + (i < lines.length - 1 ? "," : ""));
      });
      out.push("  ].join(\"\\n\")" + (n < names.length - 1 ? "," : ""));
      if (n < names.length - 1) out.push("");
    });
    out.push("};");
    document.getElementById("report").textContent = out.join("\n") + "\n";
    document.documentElement.setAttribute("data-done", "record");
  }

  window.WPETest = {
    test: test, after: after, assert: assert, run: run, record: record,
    mount: mount, make: make, caretToEnd: caretToEnd, selectAll: selectAll,
    type: type, paste: paste, drop: drop, key: key, count: count, text: text
  };
})();
