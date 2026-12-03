# Changelog

## 2.1.2

- `destroy()` leaves the class `wpe-editor` on an element that already had it before the
  editor was created. It used to remove the class even then, which took away the styling of a
  page that uses that class name itself.

## 2.1.1

- The link box's placeholder is drawn at three quarters of the box's text colour (2.1.0: 60%).
  At 60% it was readable when that text was black or nearly white, and too faint when it was a
  grey: a dark grey text on white left the placeholder at 3.3:1, under the 4.5:1 mark. Setting
  `--wpe-pop-muted` still overrides it.

## 2.1.0

- After the `bulletList` or `numberedList` button, the cursor stays where it was. Before, in
  Chrome, it jumped to the start of the line: a person who typed a line and then made it a
  list item went on typing in front of what they had written.
- The link box's placeholder (`https://`) is readable on a dark popover. It was the browser's
  own grey, which is too faint there. It is now a lighter shade of the box's text colour, so it
  follows `--wpe-pop-fg`, and a new custom property, `--wpe-pop-muted`, sets it directly.

## 2.0.0

Two defaults change. Everything else is the same as 1.2.0.

- **`autofocus` is now `false` by default.** Creating an editor no longer takes the keyboard
  focus, and so no longer scrolls the page to it. For the old behaviour, pass
  `autofocus: true`.
- **`tab` is now `"focus"` by default.** Tab moves on to the next field, as in any form,
  instead of typing four spaces. For the old behaviour, pass `tab: "indent"`.

If you already pass both options, nothing changes for you. If you load the package from a CDN
with `@1` in the address, you stay on 1.x until you change it to `@2`.

## 1.2.0

Nothing in this version changes how an existing page behaves, apart from the fixes listed
first. Everything else is an option that is off until you ask for it.

### Security fixes

- **Content inside a tag the cleaner does not keep was not cleaned.** The cleaner dropped the
  tag and kept its content, but never looked at that content. So
  `<section><img src="x" onerror="..."></section>` came out of a paste with its `onerror`
  attribute, and the content of a `<form>` kept its `<input>` and `<button>`. The same was true
  of everything inside `<font>`. All of it is cleaned now.
- **Pasted and dropped links are checked against `linkSchemes`**, like links typed in the
  toolbar's link box. A link whose scheme is not allowed keeps its text and loses its `<a>`.
  Before, a `javascript:` link could not be typed but could be pasted.

The cleaner is still not a security boundary: see the Security section of the README.

### Behaviour that changes

- `linkSchemes` now defaults to `["http", "https", "mailto"]` (before: `["http", "https"]`), so
  that a paste from Word keeps its e-mail links. The toolbar's link box therefore accepts an
  e-mail address by default. Pass `linkSchemes: ["http", "https"]` for the old list.
- A pasted link without a scheme (a relative address, Word's `#_Toc…` links) and an `<a>`
  without `href` (Word's bookmarks) lose their `<a>` and keep their text. They pointed nowhere
  after a paste.
- Nested bullets pasted from Word share one `<ul>` per level. Before, every nested bullet got a
  `<ul>` of its own. It looks the same and is correct HTML now.
- `destroy()` puts the element back as the constructor found it: it removes the classes it
  added and restores `contenteditable` and `data-placeholder`. Before, they were left behind.
- Shift+Tab is no longer taken by the editor (it typed four spaces, like Tab): it moves the
  focus back, as everywhere else. Escape followed by Tab moves it forward. A keyboard user can
  now always leave the editor.
- Coming back from the source view fires `input`, because the content may have been edited.
- Dragging selected text inside the editor moves it, as in any text box. Before, the editor
  inserted a copy and left the original where it was.

### New

- Options `autofocus` and `tab`, to stop the editor from taking the focus when it is created
  and from keeping the Tab key. **The defaults are unchanged in 1.x (`true` and `"indent"`) and
  will change in 2.0 (`false` and `"focus"`).** Pass them explicitly now and nothing changes
  for you then.
- Options `images: false` and `fonts: false`: a paste or drop keeps no picture, or no font
  family and size. Also as options of `WordCleaner.clean(html, options)`, with `linkSchemes`.
- Option `transformPaste(html)`: your own function between cleaning and insertion.
- Option `onChange(html)`: called once per change by a person, not for `setHTML`.
- Option `readOnly` and method `setReadOnly(boolean)`.
- Method `focus()`.
- Toolbar buttons `bulletList` and `numberedList`. `toolbar: true` shows them.
- `editor.css` (`word-paste-editor/editor.css`): draws the `placeholder` option, which until
  now needed a CSS rule of your own. The placeholder also comes back after a person deletes
  everything.
- `toolbar.css`: every colour is a custom property (`--wpe-bg`, `--wpe-fg`, …) with the old
  colour as its fallback. Nothing changes until you set one.
- Type declarations (`editor.d.ts`, `word-cleaner.d.ts`).
- `AGENTS.md`: the package's facts for AI agents, shipped in the package.
- A test suite that runs in a real browser (`npm test`), with fixtures of Word's clipboard HTML.

## 1.1.1

- A Word paragraph border no longer underlines every line of the paragraphs inside it.

## 1.1.0

- Optional formatting toolbar.
- Word's list numbers are kept as literal text.

## 1.0.2

- Fix a `createElement` error when cleaning empty Word paragraphs.

## 1.0.0

- First release on npm.
