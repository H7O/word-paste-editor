/* Tests of WordPasteEditor in a real page: focus, keys, paste, drop, toolbar, life cycle. */
(function () {
  "use strict";

  var T = WPETest;
  var test = T.test;
  var assert = T.assert;

  /** Let queued events run: "selectionchange" is delivered a moment after the selection moved. */
  function tick() {
    return new Promise(function (resolve) { setTimeout(resolve, 30); });
  }

  function toolbarOf(el) {
    return el.parentNode.querySelector(".wpe-toolbar");
  }

  function button(el, name) {
    return toolbarOf(el).querySelector(".wpe-tb-" + name);
  }

  // ────────── Focus ───────────────────────────────────────────

  test("the constructor leaves the focus alone by default, and takes it with autofocus: true", function () {
    var other = document.createElement("input");
    document.getElementById("stage").appendChild(other);
    T.after(function () { other.parentNode.removeChild(other); });

    other.focus();
    var quiet = T.mount();
    T.make(quiet, { toolbar: true, placeholder: "p" });
    assert.ok(document.activeElement === other, "by default the focus stays where it was");

    var eager = T.mount();
    T.make(eager, { autofocus: true });
    assert.ok(document.activeElement === eager, "autofocus: true takes the focus");
  });

  test("focus() moves the focus into the editor", function () {
    var el = T.mount();
    var editor = T.make(el);
    assert.ok(document.activeElement !== el);
    editor.focus();
    assert.ok(document.activeElement === el);
  });

  // ────────── Tab ─────────────────────────────────────────────

  test("tab: \"indent\" types four spaces, and the keyboard can still leave", function () {
    var el = T.mount();
    T.make(el, { tab: "indent" });
    T.caretToEnd(el);

    assert.ok(T.key(el, "Tab").defaultPrevented, "Tab is taken");
    assert.equal(T.text(el), "    ");

    assert.ok(!T.key(el, "Tab", { shiftKey: true }).defaultPrevented, "Shift+Tab is the browser's: it goes back");
    assert.equal(T.text(el), "    ");

    T.key(el, "Escape");
    assert.ok(!T.key(el, "Tab").defaultPrevented, "after Escape, Tab is the browser's: it goes on");
    assert.ok(T.key(el, "Tab").defaultPrevented, "and only that one Tab");
    assert.equal(T.text(el), "        ");
  });

  test("by default, and with tab: \"focus\", Tab is left to the browser", function () {
    [undefined, { tab: "focus" }].forEach(function (options) {
      var el = T.mount();
      T.make(el, options);
      T.caretToEnd(el);
      assert.ok(!T.key(el, "Tab").defaultPrevented);
      assert.ok(!T.key(el, "Tab", { shiftKey: true }).defaultPrevented);
      assert.equal(el.innerHTML, "");
    });
  });

  // ────────── Paste and drop ──────────────────────────────────

  test("a list pasted from Word keeps the numbers Word showed", function () {
    var el = T.mount();
    T.make(el);
    var ev = T.paste(el, { html: WPE_FIXTURES.numberedList, text: "the plain text is not used" });
    assert.ok(ev.defaultPrevented, "the editor handles the paste itself");

    var text = T.text(el);
    ["1. Collect the requirements", "2. Agree on the scope", "(a) With the client",
      "(b) With the delivery team", "3. Write the plan", "4. Sign off"
    ].forEach(function (line) {
      assert.ok(text.indexOf(line) >= 0, "missing: " + line);
    });
    assert.ok(!/mso-|class=|<o:p/i.test(el.innerHTML), "nothing of Word's markup is left");
  });

  test("a drop is cleaned like a paste", function () {
    var el = T.mount();
    T.make(el);
    var ev = T.drop(el, { html: WPE_FIXTURES.bullets });
    assert.ok(ev.defaultPrevented);
    assert.equal(el.querySelectorAll("ul").length, 3, "one list per level");
    assert.ok(!/mso-|class=/i.test(el.innerHTML));
  });

  test("text dragged inside the editor is the browser's to move, and is not inserted again", function () {
    var el = T.mount("<p>one two</p>");
    T.make(el);
    var other = T.mount();
    T.make(other, { autofocus: false });

    // A drag that starts in the editor: the browser fills in the data, the editor marks it
    var data = new DataTransfer();
    data.setData("text/html", "<b>two</b>");
    data.setData("text/plain", "two");
    el.dispatchEvent(new DragEvent("dragstart", { dataTransfer: data, bubbles: true, cancelable: true }));

    var over = new DragEvent("dragover", { dataTransfer: data, bubbles: true, cancelable: true });
    el.dispatchEvent(over);
    assert.ok(!over.defaultPrevented, "dragging over its own editor is left to the browser");

    assert.ok(!T.drop(el, data).defaultPrevented, "and so is the drop: the browser moves the text");
    assert.equal(el.innerHTML, "<p>one two</p>", "the editor did not insert a second copy");

    // Dropped on another editor, the same drag is new content there
    assert.ok(T.drop(other, data).defaultPrevented);
    assert.ok(T.text(other).indexOf("two") >= 0);

    // And a drag from outside is still cleaned and inserted
    assert.ok(T.drop(el, { html: "<i>from outside</i>" }).defaultPrevented);
    assert.ok(T.text(el).indexOf("from outside") >= 0);
  });

  test("pasted plain text is inserted as text", function () {
    var el = T.mount();
    T.make(el);
    T.paste(el, { text: "a <b> & c\nsecond line" });
    assert.equal(el.querySelectorAll("b").length, 0);
    assert.ok(el.innerHTML.indexOf("a &lt;b&gt; &amp; c<br>second line") >= 0, el.innerHTML);
  });

  test("a pasted javascript: link loses its link and keeps its text", function () {
    var el = T.mount();
    T.make(el);
    T.paste(el, { html: '<p>See <a href="javascript:alert(1)">this</a> and <a href="https://example.com/">that</a>.</p>' });
    var links = el.querySelectorAll("a");
    assert.equal(links.length, 1);
    assert.equal(links[0].getAttribute("href"), "https://example.com/");
    assert.ok(T.text(el).indexOf("See this and that.") >= 0);
  });

  test("linkSchemes applies to pasted and dropped links too", function () {
    var html = '<p><a href="https://a.example/">a</a> <a href="http://b.example/">b</a> <a href="mailto:c@example.com">c</a></p>';

    var byDefault = T.mount();
    T.make(byDefault);
    T.paste(byDefault, { html: html });
    assert.equal(byDefault.querySelectorAll("a").length, 3, "http, https and mailto are the default");

    var strict = T.mount();
    T.make(strict, { linkSchemes: ["https"] });
    T.paste(strict, { html: html });
    T.drop(strict, { html: html });
    var hrefs = Array.prototype.map.call(strict.querySelectorAll("a"), function (a) { return a.getAttribute("href"); });
    assert.equal(hrefs.join(" "), "https://a.example/ https://a.example/");
  });

  test("images: false and fonts: false shape what a paste keeps", function () {
    var html = '<p style="font-family: Arial; font-size: 20pt; color: red">text<img src="https://example.com/a.png" alt=""></p>';

    var plain = T.mount();
    T.make(plain, { images: false, fonts: false });
    T.paste(plain, { html: html });
    assert.equal(plain.querySelectorAll("img").length, 0);
    assert.ok(!/font-family|font-size/.test(plain.innerHTML), plain.innerHTML);
    assert.ok(/color:\s*red/.test(plain.innerHTML), "the colour stays");

    // A copied picture has neither HTML nor text: the browser would insert an <img>
    assert.ok(T.paste(plain, {}).defaultPrevented, "a picture-only paste is refused");

    var rich = T.mount();
    T.make(rich);
    T.paste(rich, { html: html });
    assert.equal(rich.querySelectorAll("img").length, 1);
    assert.ok(/font-family/.test(rich.innerHTML));
    assert.ok(!T.paste(rich, {}).defaultPrevented, "by default a picture-only paste is the browser's");
  });

  test("transformPaste sees the cleaned HTML and decides what is inserted", function () {
    var seen = [];
    var el = T.mount();
    T.make(el, {
      transformPaste: function (html) {
        seen.push(html);
        return html.replace(/secret/g, "****");
      }
    });

    T.paste(el, { html: '<p onclick="x()" class="c">a secret</p>' });
    assert.equal(seen[0], "<p>a secret</p>", "it gets the HTML after cleaning");
    assert.ok(T.text(el).indexOf("a ****") >= 0, "what it returns is inserted");

    T.paste(el, { text: "plain <secret>" });
    assert.equal(seen[1], "plain &lt;secret&gt;", "pasted plain text passes through it, escaped");

    T.drop(el, { html: "<b>dropped secret</b>" });
    assert.equal(seen[2], "<b>dropped secret</b>", "and so does a drop");
    assert.ok(T.text(el).indexOf("secret") < 0);

    var closed = T.mount();
    T.make(closed, { transformPaste: function () { return ""; } });
    var inputs = T.count(closed, "input");
    var ev = T.paste(closed, { html: "<p>anything</p>" });
    assert.ok(ev.defaultPrevented, "the browser does not paste either");
    assert.equal(closed.innerHTML, "", "an empty string inserts nothing");
    assert.equal(inputs.n, 0);
  });

  // ────────── Change events ───────────────────────────────────

  test("\"input\" fires for typing, paste and the toolbar, and not for setHTML", async function () {
    var el = T.mount();
    var editor = T.make(el, { toolbar: true });
    var inputs = T.count(el, "input");

    editor.setHTML("<p>set</p>");
    assert.equal(inputs.n, 0, "setHTML is silent");
    assert.equal(editor.getHTML(), "<p>set</p>");

    T.type(el, "x");
    assert.equal(inputs.n, 1, "typing");

    T.paste(el, { html: "<i>pasted</i>" });
    assert.ok(inputs.n >= 2, "paste");

    var before = inputs.n;
    T.selectAll(el);
    await tick();
    button(el, "bold").click();
    assert.ok(inputs.n > before, "a toolbar action");
    assert.ok(el.querySelector("b, strong") || /font-weight/.test(el.innerHTML), "and the text is bold");
  });

  test("onChange is called once per change with the HTML, and not for setHTML", async function () {
    var calls = [];
    var el = T.mount();
    var editor = T.make(el, { toolbar: true, onChange: function (html) { calls.push(html); } });

    editor.setHTML("<p>start</p>");
    assert.equal(calls.length, 0, "setHTML is silent");

    T.type(el, "!");
    assert.equal(calls.length, 1, "typing");
    assert.equal(calls[0], el.innerHTML);

    T.paste(el, { html: "<i>pasted</i>" });
    assert.equal(calls.length, 2, "paste");

    T.selectAll(el);
    await tick();
    button(el, "bold").click();
    assert.equal(calls.length, 3, "one call for one toolbar action, although it fires \"input\" twice");
    assert.equal(calls[2], editor.getHTML());

    editor.setHTML(calls[2]);
    assert.equal(calls.length, 3, "still silent");
  });

  test("an edit in the source view comes back as a change", function () {
    var el = T.mount("<p>one</p>");
    var source = document.createElement("textarea");
    var toggle = document.createElement("button");
    toggle.type = "button";
    el.parentNode.appendChild(source);
    el.parentNode.appendChild(toggle);

    var calls = [];
    T.make(el, { sourceView: source, sourceToggle: toggle, toolbar: true, onChange: function (html) { calls.push(html); } });
    var inputs = T.count(el, "input");

    toggle.click();
    assert.ok(button(el, "bold").disabled, "the toolbar is off in the source view");
    source.value = "<p>edited</p>";
    toggle.click();

    assert.equal(el.innerHTML, "<p>edited</p>");
    assert.equal(inputs.n, 1);
    assert.equal(calls.length, 1);
    assert.ok(!button(el, "bold").disabled);
  });

  // ────────── Read-only ───────────────────────────────────────

  test("read-only: not editable, toolbar off, paste, drop and Tab ignored, and back again", function () {
    var el = T.mount("<p>fixed</p>");
    var editor = T.make(el, { toolbar: true, readOnly: true, tab: "indent" });
    var buttons = toolbarOf(el).querySelectorAll("button");

    assert.equal(el.getAttribute("contenteditable"), "false");
    assert.ok(el.classList.contains("wpe-readonly"));
    assert.ok(Array.prototype.every.call(buttons, function (b) { return b.disabled; }), "every toolbar button is disabled");

    assert.ok(!T.paste(el, { html: "<b>no</b>" }).defaultPrevented);
    assert.ok(!T.drop(el, { html: "<b>no</b>" }).defaultPrevented);
    assert.ok(!T.key(el, "Tab").defaultPrevented);
    assert.equal(el.innerHTML, "<p>fixed</p>");

    editor.setHTML("<p>set while read-only</p>");
    assert.equal(el.innerHTML, "<p>set while read-only</p>", "setHTML still works");

    editor.setReadOnly(false);
    assert.equal(el.getAttribute("contenteditable"), "true");
    assert.ok(!el.classList.contains("wpe-readonly"));
    assert.ok(Array.prototype.every.call(buttons, function (b) { return !b.disabled; }));
    T.paste(el, { html: "<b>yes</b>" });
    assert.ok(T.text(el).indexOf("yes") >= 0);
    assert.ok(T.key(el, "Tab").defaultPrevented, "and Tab indents again");
  });

  test("aria-readonly is set only on an element the page calls a text box", function () {
    var box = T.mount("", { role: "textbox" });
    var editor = T.make(box, { autofocus: false });
    editor.setReadOnly(true);
    assert.equal(box.getAttribute("aria-readonly"), "true");
    editor.setReadOnly(false);
    assert.equal(box.getAttribute("aria-readonly"), null);

    var plain = T.mount();
    T.make(plain, { autofocus: false, readOnly: true });
    assert.equal(plain.getAttribute("aria-readonly"), null);
  });

  // ────────── Placeholder ─────────────────────────────────────

  test("the placeholder shows while the editor is empty, also after everything was deleted", function () {
    var el = T.mount();
    var editor = T.make(el, { placeholder: "Type here" });
    function shown() { return getComputedStyle(el, "::before").content; }

    assert.equal(el.getAttribute("data-placeholder"), "Type here");
    assert.ok(el.classList.contains("wpe-editor"));
    assert.ok(el.classList.contains("wpe-empty"));
    assert.equal(shown(), '"Type here"', "editor.css draws it");

    T.type(el, "a");
    assert.ok(!el.classList.contains("wpe-empty"));
    assert.equal(shown(), "none");

    T.selectAll(el);
    document.execCommand("delete");
    assert.ok(el.classList.contains("wpe-empty"), "deleted by a person: " + JSON.stringify(el.innerHTML));

    var states = [
      ["<br>", true], ["<p><br></p>", true], ["<div><br></div>", true], [" \n ", true], ["<b></b>", true],
      ["<p><br></p><p><br></p>", false], ["text", false], ["&nbsp;", false],
      ['<img src="data:,">', false], ["<ul><li><br></li></ul>", false], ["<table><tr><td></td></tr></table>", false], ["<hr>", false]
    ];
    states.forEach(function (state) {
      editor.setHTML(state[0]);
      assert.equal(el.classList.contains("wpe-empty"), state[1], "empty for " + JSON.stringify(state[0]));
    });
  });

  // ────────── Toolbar ─────────────────────────────────────────

  test("the list buttons make real lists", async function () {
    var el = T.mount("<div>one</div><div>two</div>");
    T.make(el, { toolbar: ["bulletList", "numberedList"] });

    T.selectAll(el);
    await tick();
    button(el, "bulletList").click();
    assert.equal(el.querySelectorAll("ul > li").length, 2);
    await tick();
    assert.equal(button(el, "bulletList").getAttribute("aria-pressed"), "true", "the button shows the list is on");

    button(el, "numberedList").click();
    assert.equal(el.querySelectorAll("ol > li").length, 2);
    assert.equal(el.querySelectorAll("ul").length, 0);
  });

  /** The editor's text with "|" where the cursor is. The browser rebuilds the line, so nodes cannot be compared. */
  function cursorIn(el) {
    var sel = window.getSelection();
    var upToCursor = document.createRange();
    upToCursor.selectNodeContents(el);
    upToCursor.setEnd(sel.anchorNode, sel.anchorOffset);
    var before = upToCursor.toString();
    return before + "|" + el.textContent.slice(before.length);
  }

  function textNodes(el) {
    var walker = document.createTreeWalker(el, 4, null, false);
    var nodes = [];
    var node;
    while ((node = walker.nextNode())) nodes.push(node);
    return nodes;
  }

  test("after a list button the cursor is still where the person left it", async function () {
    // Chrome puts a plain cursor at the start of the line when the line becomes a list item.
    // Each case: the content, which text node the cursor is in, and where in it (-1: at its end).
    var cases = [
      ["abcdef", 0, -1],                                              // a line just typed
      ["<div>abcdef</div>", 0, 2],                                    // the middle of a line
      ["<div>abcdef</div>", 0, 0],                                    // its start
      ["<div>one</div><div>two</div><div>three</div>", 1, -1],        // a later line
      ["<div>abc<b>def</b>ghi</div>", 1, 0],                          // where bold text begins
      ["<ol><li>one</li><li>two</li></ol>", 1, 2],                    // in a list already
      ["<table><tbody><tr><td>cell text</td></tr></tbody></table>", 0, 4],
      ["<div>ab😀</div>", 0, -1],                           // after an emoji (two code units)
      ["<div dir=\"rtl\">مَرْحَبًا</div>", 0, -1] // Arabic with vowel marks
    ];
    var names = ["numberedList", "bulletList"];

    for (var n = 0; n < names.length; n++) {
      for (var c = 0; c < cases.length; c++) {
        var el = T.mount(cases[c][0]);
        T.make(el, { toolbar: ["bulletList", "numberedList"] });
        var node = textNodes(el)[cases[c][1]];
        var at = cases[c][2] < 0 ? node.length : cases[c][2];
        el.focus();
        window.getSelection().setBaseAndExtent(node, at, node, at);
        await tick();

        var before = cursorIn(el);
        button(el, names[n]).click();
        assert.equal(cursorIn(el), before, names[n] + " on " + cases[c][0]);
        assert.ok(window.getSelection().isCollapsed, names[n] + ": still a plain cursor, nothing selected");
      }
    }

    // What it is for: type a line, make it a list item, go on typing
    var typed = T.mount();
    T.make(typed, { toolbar: ["numberedList"] });
    T.type(typed, "abc");
    await tick();
    button(typed, "numberedList").click();
    document.execCommand("insertText", false, "!");
    assert.equal(typed.innerHTML, "<ol><li>abc!</li></ol>");

    // Several lines selected: they all become items, and stay selected
    var two = T.mount("<div>one</div><div>two</div>");
    T.make(two, { toolbar: ["bulletList"] });
    two.focus();
    window.getSelection().setBaseAndExtent(textNodes(two)[0], 1, textNodes(two)[1], 2);
    await tick();
    var selected = window.getSelection().toString().replace(/\s/g, "");
    button(two, "bulletList").click();
    assert.equal(two.querySelectorAll("ul > li").length, 2);
    assert.equal(window.getSelection().toString().replace(/\s/g, ""), selected);
    assert.equal(selected, "netw");
  });

  // ────────── Popover colours ─────────────────────────────────

  /** A computed colour as [r, g, b, alpha]: "rgb(1, 2, 3)", "rgba(...)" or "color(srgb 0 0 0 / 0.6)". */
  function parseColor(css) {
    var m = /^rgba?\(([^)]+)\)$/.exec(css);
    if (m) {
      var p = m[1].split(/[\s,\/]+/).map(parseFloat);
      return [p[0], p[1], p[2], p.length > 3 ? p[3] : 1];
    }
    m = /^color\(srgb ([\d.e-]+) ([\d.e-]+) ([\d.e-]+)(?: \/ ([\d.e-]+))?\)$/.exec(css);
    if (m) return [m[1] * 255, m[2] * 255, m[3] * 255, m[4] === undefined ? 1 : parseFloat(m[4])];
    throw new Error("cannot read the colour " + css);
  }

  /** The contrast between a text colour and the opaque background it lies on (WCAG's formula). */
  function contrast(text, background) {
    var fg = parseColor(text);
    var bg = parseColor(background);
    function luminance(c) {
      var v = [0, 1, 2].map(function (i) {
        var x = (fg === c ? fg[i] * fg[3] + bg[i] * (1 - fg[3]) : c[i]) / 255; // see-through text shows its background
        return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4);
      });
      return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2];
    }
    var a = luminance(fg);
    var b = luminance(bg);
    return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
  }

  test("text in the popovers is readable, in the default colours and on a dark popover", async function () {
    var themes = {
      "default colours": {},
      // What a dark page sets. Note: no --wpe-pop-muted. The placeholder has to follow --wpe-pop-fg.
      "a dark popover": {
        "--wpe-bg": "#1f2937", "--wpe-fg": "#e5e7eb", "--wpe-border": "#4b5563",
        "--wpe-pop-bg": "#191c22", "--wpe-pop-fg": "#e5e7eb",
        "--wpe-primary-bg": "#1d4ed8", "--wpe-primary-fg": "#ffffff", "--wpe-danger": "#fca5a5"
      },
      // Text that is a grey and not black: the placeholder is a share of it, and a
      // share of 60% fell under the mark in both of these.
      "dark grey text on white": { "--wpe-pop-bg": "#ffffff", "--wpe-pop-fg": "#374151" },
      "light grey text on a mid-dark popover": {
        "--wpe-bg": "#2b3038", "--wpe-fg": "#e4e6e8", "--wpe-border": "#59616c",
        "--wpe-pop-bg": "#363c44", "--wpe-pop-fg": "#e4e6e8",
        "--wpe-primary-bg": "#1d4ed8", "--wpe-primary-fg": "#ffffff", "--wpe-danger": "#fecaca"
      }
    };

    for (var name in themes) {
      var el = T.mount();
      for (var property in themes[name]) el.parentNode.style.setProperty(property, themes[name][property]);
      T.make(el, { toolbar: true });
      T.caretToEnd(el);
      await tick();

      var readable = function (what, text, background) {
        var ratio = contrast(text, background);
        assert.ok(ratio >= 4.5, name + ", " + what + ": contrast " + ratio.toFixed(2) + " is under 4.5 (" + text + " on " + background + ")");
      };
      var style = function (node, pseudo) { return getComputedStyle(node, pseudo || null); };

      // The link popover, with its error line showing
      button(el, "link").click();
      var pop = toolbarOf(el).querySelector(".wpe-tb-linkpop");
      var input = pop.querySelector("input");
      input.value = "javascript:alert(1)";
      pop.querySelector(".wpe-tb-primary").click();
      var popBg = style(pop).backgroundColor;
      var primary = pop.querySelector(".wpe-tb-primary");

      readable("the label", style(pop.querySelector(".wpe-tb-label")).color, popBg);
      readable("the typed address", style(input).color, style(input).backgroundColor);
      readable("the placeholder", style(input, "::placeholder").color, style(input).backgroundColor);
      readable("the main button", style(primary).color, style(primary).backgroundColor);
      readable("the error", style(pop.querySelector(".wpe-tb-err")).color, popBg);
      assert.ok(style(input, "::placeholder").color !== style(input).color, name + ": the placeholder is lighter than typed text");
      button(el, "link").click();

      // The colour popover
      button(el, "highlight").click();
      var colours = toolbarOf(el).querySelector(".wpe-tb-pop");
      var none = colours.querySelector(".wpe-tb-textbtn");
      readable("the \"No colour\" button", style(none).color, style(none).backgroundColor);
      readable("the \"More colours\" label", style(colours.querySelector(".wpe-tb-more")).color, style(colours).backgroundColor);
      button(el, "highlight").click();
    }

    // And a page can set the placeholder's colour itself
    var own = T.mount();
    own.parentNode.style.setProperty("--wpe-pop-muted", "rgb(1, 2, 3)");
    T.make(own, { toolbar: ["link"] });
    T.caretToEnd(own);
    await tick();
    button(own, "link").click();
    assert.equal(getComputedStyle(toolbarOf(own).querySelector("input"), "::placeholder").color, "rgb(1, 2, 3)");
  });

  test("toolbar: true shows every button", function () {
    var el = T.mount();
    T.make(el, { toolbar: true });
    var names = Array.prototype.map.call(toolbarOf(el).querySelectorAll(".wpe-tb-btn"), function (b) {
      return b.className.replace("wpe-tb-btn wpe-tb-", "");
    });
    assert.equal(names.join(" "),
      "bold italic underline color highlight bulletList numberedList alignLeft alignCenter alignRight justify link unlink clear");
    assert.ok(toolbarOf(el).nextSibling === el, "the toolbar sits just before the editor element");
  });

  test("the link box accepts only the allowed schemes", async function () {
    var el = T.mount();
    T.make(el, { toolbar: ["link"] });
    T.caretToEnd(el);
    await tick();

    function enter(address) {
      if (!toolbarOf(el).querySelector(".wpe-tb-linkpop")) button(el, "link").click();
      var pop = toolbarOf(el).querySelector(".wpe-tb-linkpop");
      pop.querySelector("input").value = address;
      pop.querySelector(".wpe-tb-primary").click();
      return toolbarOf(el).querySelector(".wpe-tb-linkpop");
    }

    var stillOpen = enter("javascript:alert(1)");
    assert.ok(stillOpen && !stillOpen.querySelector(".wpe-tb-err").hidden, "refused, with a message");
    assert.equal(el.querySelectorAll("a").length, 0);

    assert.ok(!enter("example.com/page"), "accepted: the box closes");
    assert.equal(el.querySelector("a").getAttribute("href"), "https://example.com/page", "a bare domain gets https://");

    T.caretToEnd(el);
    await tick();
    enter("someone@example.com");
    assert.equal(el.querySelectorAll("a")[1].getAttribute("href"), "mailto:someone@example.com", "a bare address gets mailto:");
  });

  test("inside a form, the toolbar never submits it and adds no field to it", async function () {
    var form = document.createElement("form");
    var submits = 0;
    form.addEventListener("submit", function (e) { e.preventDefault(); submits++; });
    document.getElementById("stage").appendChild(form);
    T.after(function () { form.parentNode.removeChild(form); });

    var el = document.createElement("div");
    form.appendChild(el);
    T.make(el, { toolbar: true });
    T.caretToEnd(el);
    await tick();

    ["color", "link"].forEach(function (name) {
      button(el, name).click(); // opens its popover
      var pop = toolbarOf(el).querySelector(".wpe-tb-pop");
      Array.prototype.forEach.call(pop.querySelectorAll("button"), function (b) {
        assert.equal(b.type, "button", name + " popover");
      });
      Array.prototype.forEach.call(pop.querySelectorAll("input"), function (i) {
        assert.equal(i.name, "", "an input without a name is not sent with the form");
      });
      if (name === "link") {
        var enter = new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true });
        pop.querySelector("input").dispatchEvent(enter);
        assert.ok(enter.defaultPrevented, "Enter in the link box does not reach the form");
      }
      button(el, name).click(); // closes it
    });

    Array.prototype.forEach.call(toolbarOf(el).querySelectorAll("button"), function (b) {
      assert.equal(b.type, "button");
      b.click();
    });
    assert.equal(submits, 0);
  });

  // ────────── Life cycle ──────────────────────────────────────

  test("destroy() removes the toolbar and every listener, and puts the element back", function () {
    // Count the listeners the editor keeps on document
    var live = {};
    var add = document.addEventListener;
    var remove = document.removeEventListener;
    document.addEventListener = function (type) {
      live[type] = (live[type] || 0) + 1;
      return add.apply(document, arguments);
    };
    document.removeEventListener = function (type) {
      live[type] = (live[type] || 0) - 1;
      return remove.apply(document, arguments);
    };
    T.after(function () {
      document.addEventListener = add;
      document.removeEventListener = remove;
    });

    var el = T.mount("<p>keep</p>", { role: "textbox", "class": "mine" });
    var editor = new WordPasteEditor(el, { toolbar: true, placeholder: "p", readOnly: true, tab: "indent" });
    assert.equal(live.selectionchange, 1);
    assert.equal(live.mousedown, 1);
    assert.equal(Object.keys(live).length, 2, "nothing else on document: " + Object.keys(live));

    editor.destroy();
    assert.equal(live.selectionchange, 0);
    assert.equal(live.mousedown, 0);
    assert.equal(toolbarOf(el), null);
    assert.equal(el.getAttribute("contenteditable"), null);
    assert.equal(el.getAttribute("data-placeholder"), null);
    assert.equal(el.getAttribute("aria-readonly"), null);
    assert.equal(el.className, "mine");
    assert.equal(el.innerHTML, "<p>keep</p>", "the content stays");

    var inputs = T.count(el, "input");
    assert.ok(!T.paste(el, { html: "<b>x</b>" }).defaultPrevented, "no paste handler is left");
    assert.ok(!T.key(el, "Tab").defaultPrevented, "nor a key handler");
    assert.equal(inputs.n, 0);

    // What the page itself had set stays as the page set it
    var own = T.mount("", { contenteditable: "true", "data-placeholder": "the page's own", "class": "wpe-editor mine" });
    new WordPasteEditor(own, { placeholder: "not used", autofocus: false }).destroy();
    assert.equal(own.getAttribute("contenteditable"), "true");
    assert.equal(own.getAttribute("data-placeholder"), "the page's own");
    assert.equal(own.className, "wpe-editor mine", "also the class wpe-editor, when the page had it there first");
  });

  test("create, destroy, create on one element leaves one working editor (React StrictMode)", function () {
    var el = T.mount();
    var options = { toolbar: true, autofocus: false, tab: "focus", placeholder: "p" };

    new WordPasteEditor(el, options).destroy();
    var editor = T.make(el, options);

    assert.equal(el.parentNode.querySelectorAll(".wpe-toolbar").length, 1);
    assert.equal(el.getAttribute("contenteditable"), "true");
    assert.ok(el.classList.contains("wpe-empty"));

    var inputs = T.count(el, "input");
    T.paste(el, { html: "<p>once</p>" });
    assert.equal(T.text(el).split("once").length - 1, 1, "pasted once, not twice");
    assert.equal(inputs.n, 1);
    assert.equal(editor.getHTML(), el.innerHTML);
  });
})();
