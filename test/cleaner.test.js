/* Tests of WordCleaner.clean: what a paste keeps, and what it must never keep. */
(function () {
  "use strict";

  var test = WPETest.test;
  var assert = WPETest.assert;
  var clean = WordCleaner.clean;

  // ────────── Pasting from Word: the recorded contract ────────

  Object.keys(WPE_FIXTURES).forEach(function (name) {
    test("fixture " + name + " comes out as recorded in expected.js", function () {
      assert.ok(WPE_EXPECTED.hasOwnProperty(name), "expected.js has no entry for this fixture");
      var got = clean(WPE_FIXTURES[name]).split("\n");
      var want = WPE_EXPECTED[name].split("\n");
      for (var i = 0; i < Math.max(got.length, want.length); i++) {
        assert.equal(got[i], want[i], "line " + (i + 1));
      }
    });
  });

  test("Word's numbers become text at the start of their paragraphs", function () {
    var div = document.createElement("div");
    div.innerHTML = clean(WPE_FIXTURES.numberedList);
    var lines = Array.prototype.map.call(div.querySelectorAll("p"), function (p) { return p.textContent; });
    assert.equal(lines.join(" | "), [
      "Steps for the release:",
      "1. Collect the requirements",
      "2. Agree on the scope",
      "(a) With the client",
      "(b) With the delivery team",
      "3. Write the plan",
      "A note between two parts of the same list.",
      "4. Sign off"
    ].join(" | "));
    assert.equal(div.querySelectorAll("ol, ul, li").length, 0, "numbered items are paragraphs, not a list");
  });

  test("a serial-number column keeps one number per cell", function () {
    var div = document.createElement("div");
    div.innerHTML = clean(WPE_FIXTURES.tableWithSerialNumbers);
    var first = Array.prototype.map.call(div.querySelectorAll("tr"), function (tr) {
      return tr.querySelector("td").textContent.trim();
    });
    assert.equal(first.join(" "), "No. 1. 2. 3.");
  });

  test("nested bullets of one level share one list", function () {
    var div = document.createElement("div");
    div.innerHTML = clean(WPE_FIXTURES.bullets);
    var top = div.querySelector("ul");
    assert.equal(top.children.length, 3, "three top-level bullets");
    var second = top.children[1].querySelectorAll(":scope > ul");
    assert.equal(second.length, 1, "one nested list under the second bullet");
    assert.equal(second[0].children.length, 2, "with both second-level bullets in it");
  });

  test("isWordHTML tells Word's HTML from other HTML", function () {
    assert.equal(WordCleaner.isWordHTML(WPE_FIXTURES.numberedList), true);
    assert.equal(WordCleaner.isWordHTML(WPE_FIXTURES.googleDocs), false);
    assert.equal(clean(""), "");
    assert.equal(clean(null), "");
  });

  // ────────── What must not survive ───────────────────────────

  test("content inside a tag that is not kept is still cleaned", function () {
    assert.equal(
      clean('<section class="x"><img src="a.png" onerror="alert(1)" class="y"><p onclick="alert(2)">text</p></section>'),
      '<img src="a.png"><p>text</p>'
    );
    assert.equal(
      clean('<form action="/x"><input name="q"><button>Go</button><iframe src="//example.com"></iframe></form>'),
      "Go"
    );
    assert.equal(
      clean('<article><div><nav><b onmouseover="alert(1)" id="deep">deep</b></nav></div></article>'),
      "<div><b>deep</b></div>"
    );
  });

  test("content inside <font> is cleaned, and the font becomes a cleaned span", function () {
    assert.equal(
      clean('<font color="red"><img src="a.png" onerror="alert(1)"><i class="z">x</i></font>'),
      '<span style="color: red"><img src="a.png"><i>x</i></span>'
    );
    assert.equal(
      clean('<font color="red; position: fixed; top: 0">x</font>'),
      '<span style="color: red">x</span>'
    );
  });

  test("scripts, styles, comments and event handlers never survive", function () {
    var out = clean(
      '<div onclick="a()"><script>alert(1)<\/script><style>p{}</style><!-- note -->' +
      '<svg onload="alert(2)"><circle onclick="alert(3)"></circle></svg>' +
      '<p onfocus="alert(4)" style="color: red" data-x="1" id="i" class="c">kept</p></div>'
    );
    assert.equal(out, '<div><p style="color: red">kept</p></div>');
    assert.ok(!/\son[a-z]+\s*=/i.test(clean(WPE_FIXTURES.webPage)), "no on* attribute in the web page fixture");
  });

  // ────────── Links ───────────────────────────────────────────

  test("a pasted link is kept only when its scheme is allowed", function () {
    assert.equal(clean('<a href="https://example.com/">a</a>'), '<a href="https://example.com/">a</a>');
    assert.equal(clean('<a href="mailto:a@example.com">a</a>'), '<a href="mailto:a@example.com">a</a>');
    assert.equal(clean('<a href="javascript:alert(1)">a <b>b</b></a>'), "a <b>b</b>");
    assert.equal(clean('<a href="vbscript:x">a</a>'), "a");
    assert.equal(clean('<a href="data:text/html,x">a</a>'), "a");
    assert.equal(clean('<a href="/relative">a</a>'), "a", "no scheme");
    assert.equal(clean('<a href="#top">a</a>'), "a", "no scheme");
    assert.equal(clean('<a name="bookmark">a</a>'), "a", "no address at all");
  });

  test("a scheme is read the way a browser reads it", function () {
    // Browsers ignore spaces and control characters around an address, and
    // tabs and line breaks inside it.
    assert.equal(clean('<a href="  javascript:alert(1)">a</a>'), "a");
    assert.equal(clean('<a href="java&#9;script:alert(1)">a</a>'), "a");
    assert.equal(clean('<a href="java&#10;script:alert(1)">a</a>'), "a");
    assert.equal(clean('<a href="&#1;javascript:alert(1)">a</a>'), "a");
    assert.equal(clean('<a href="JAVASCRIPT:alert(1)">a</a>'), "a");
    assert.equal(clean('<a href="HTTPS://example.com/">a</a>'), '<a href="HTTPS://example.com/">a</a>');
  });

  test("linkSchemes replaces the default list", function () {
    var html = '<a href="https://a.example/">a</a> <a href="http://b.example/">b</a> ' +
      '<a href="mailto:c@example.com">c</a> <a href="tel:+123">d</a>';
    assert.equal(
      clean(html, { linkSchemes: ["https", "TEL"] }),
      '<a href="https://a.example/">a</a> b c <a href="tel:+123">d</a>'
    );
    assert.equal(clean(html, { linkSchemes: [] }), "a b c d");
  });

  // ────────── Options ─────────────────────────────────────────

  test("images: false drops pictures, and style values that load one", function () {
    assert.equal(
      clean('<p>a<img src="https://example.com/a.png" alt="x">b</p>', { images: false }),
      "<p>ab</p>"
    );
    assert.equal(
      clean('<p style="background: url(https://example.com/a.png); color: red">a</p>', { images: false }),
      '<p style="color: red">a</p>'
    );
    assert.equal(
      clean('<p style="background: image-set(\'a.png\' 1x); color: red">a</p>', { images: false }),
      '<p style="color: red">a</p>'
    );
    assert.equal(
      clean('<p style="background: #ff0; color: red">a</p>', { images: false }),
      // the cleaner repeats a background colour as background-color, as it always did
      '<p style="background: #ff0; color: red; background-color: #ff0">a</p>',
      "a plain colour is not a picture"
    );
    assert.ok(/<img /.test(clean(WPE_FIXTURES.formatting)), "kept by default");
    assert.ok(!/<img /.test(clean(WPE_FIXTURES.formatting, { images: false })), "gone with images: false");
  });

  test("fonts: false drops font family and size, and nothing else", function () {
    assert.equal(
      clean('<span style="font-family: Arial; font-size: 20pt; color: red; font-weight: bold">a</span>', { fonts: false }),
      '<span style="color: red; font-weight: bold">a</span>'
    );
    assert.equal(clean('<font face="Arial" size="5">a</font>', { fonts: false }), "a");
    var out = clean(WPE_FIXTURES.formatting, { fonts: false });
    assert.ok(!/font-family|font-size/.test(out), "no font left in the formatting fixture");
    assert.ok(/color: #1F3864/.test(out) && /<b>Bold<\/b>/.test(out), "colour and bold are kept");
  });

  test("options do not disturb Word's lists", function () {
    var options = { images: false, fonts: false, linkSchemes: ["https"] };
    ["numberedList", "multiLevelNumbers", "bullets", "mixedLists", "listsWithoutDefinitions",
      "listsWithoutComments", "listsFromSavedHtml", "numberedHeadings", "tableWithSerialNumbers"
    ].forEach(function (name) {
      assert.equal(clean(WPE_FIXTURES[name], options), WPE_EXPECTED[name], name);
    });
  });
})();
