# word-paste-editor

A zero-dependency HTML editor that properly handles paste from Microsoft Word — preserving tables, cell colors, fonts, formatting, and more. Toolbar-free by default, with an optional formatting toolbar.

![Vanilla JS](https://img.shields.io/badge/Vanilla-JS-F7DF1E?logo=javascript&logoColor=black)
![Zero Dependencies](https://img.shields.io/badge/Dependencies-0-brightgreen)
![License](https://img.shields.io/badge/License-MIT-green)

## Features

- **Zero dependencies** — no jQuery, no npm packages, no CDN links, no frameworks
- **No toolbar by default** — clean `contenteditable` surface, paste and go
- **Optional formatting toolbar** — bold, italic, underline, text and highlight colour, bulleted and numbered lists, alignment, links and clear formatting (see [Toolbar](#toolbar))
- **Word paste support** — intelligently cleans Word's messy HTML while preserving:
  - Table structure, borders, and cell background colors
  - Font families, sizes, and colors
  - Bold, italic, underline, strikethrough
  - Text alignment
  - Numbered lists, with the numbers Word showed kept as literal text (`1.`, `2.1`, `(a)`), including auto-numbered serial-number columns in tables
  - Bulleted lists (converts Word's `mso-list` to proper, nested `<ul>`)
  - Images
- **Cleans what is pasted** — strips Word conditional comments, XML namespace tags (`<o:p>`, `<w:*>`, `<v:*>`), `mso-*` CSS properties, scripts, event handlers, unknown tags and attributes, and links whose scheme is not allowed (see [Security](#security))
- **Shape the paste** — keep no images, keep no fonts, or pass every paste through a function of your own
- **Embeds well** — change callback, read-only state, placeholder, a themeable toolbar, type declarations, and a `destroy()` that puts the element back
- **Source view** — toggle to see/edit the clean HTML source
- **Drag-and-drop** — drop rich content with the same cleaning applied
- **Works with Google Docs** paste as well

## Security

**The cleaner tidies. It is not a security boundary.** It removes what Word and web pages add that an editor does not want, and that includes scripts, event-handler attributes and `javascript:` links. But it runs in the browser of the person who is typing, and `setHTML()` and the source view put HTML into the editor without cleaning it. If the HTML is stored, or shown to other people, sanitise it again where it is trusted: on the server, or in the page that renders it.

What can come out of a paste is listed under [What a paste keeps](#what-a-paste-keeps).

## Installation

### CDN (quickest)

```html
<script src="https://cdn.jsdelivr.net/npm/word-paste-editor@2/dist/word-cleaner.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/word-paste-editor@2/dist/editor.min.js"></script>

<!-- Only if you use the placeholder option -->
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/word-paste-editor@2/dist/editor.css">
<!-- Only if you turn on the toolbar -->
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/word-paste-editor@2/dist/toolbar.css">
```

### npm

```bash
npm install word-paste-editor
```

```js
// ES module
import WordPasteEditor from 'word-paste-editor';
import 'word-paste-editor/editor.css';   // the placeholder
import 'word-paste-editor/toolbar.css';  // the toolbar

// CommonJS
const WordPasteEditor = require('word-paste-editor');

// Cleaner only
import WordCleaner from 'word-paste-editor/cleaner';
const WordCleaner = require('word-paste-editor/cleaner');
```

Type declarations are included. Importing the modules touches no DOM, so it is safe where there is no `window` (a server render); constructing an editor and calling `WordCleaner.clean` need a browser.

### Manual

Copy `dist/editor.min.js` and `dist/word-cleaner.min.js` into your project and include them via script tags. Add `dist/editor.css` for the placeholder and `dist/toolbar.css` for the toolbar.

## Quick Start

### Script Tags

```html
<div id="editor"></div>
<textarea id="sourceView" style="display:none"></textarea>
<button id="modeToggle">View Source</button>

<script src="word-cleaner.js"></script>
<script src="editor.js"></script>
<script>
  new WordPasteEditor('#editor', {
    sourceView: '#sourceView',
    sourceToggle: '#modeToggle'
  });
</script>
```

### Minimal (no source view)

```html
<div id="editor"></div>

<script src="word-cleaner.js"></script>
<script src="editor.js"></script>
<script>
  new WordPasteEditor('#editor');
</script>
```

### In a form or an application

The defaults are made for this: the editor does not take the focus when it is created, and Tab moves on to the next field.

```js
const editor = new WordPasteEditor(element, {
  toolbar: true,
  placeholder: 'Describe the change…',
  onChange: (html) => save(html)
});
```

### On a page that is nothing but the editor

There you may want the cursor in the editor right away, and Tab to indent:

```js
new WordPasteEditor('#editor', {
  autofocus: true,   // take the focus when created
  tab: 'indent'      // Tab types four spaces; Shift+Tab, or Escape then Tab, still leaves
});
```

These two were the defaults in 1.x. See [Upgrading from 1.x](#upgrading-from-1x).

### Standalone Cleaner

Use `WordCleaner` directly in your own paste handler without the editor UI:

```js
element.addEventListener('paste', function(e) {
  var html = e.clipboardData.getData('text/html');
  if (html) {
    e.preventDefault();
    var cleaned = WordCleaner.clean(html);
    // insert cleaned HTML however you like
  }
});
```

## API

### `new WordPasteEditor(element, options)`

Creates an editor on the given element (an element, or a CSS selector).

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `sourceView` | `string \| HTMLElement` | none | Textarea element or selector for HTML source view |
| `sourceToggle` | `string \| HTMLElement` | none | Button element or selector to toggle source view |
| `placeholder` | `string` | none | Text shown while the editor is empty. Needs `editor.css` |
| `toolbar` | `boolean \| string[]` | `false` | Show a formatting toolbar: `true` for every button, or an array of button names. See [Toolbar](#toolbar) |
| `linkSchemes` | `string[]` | `["http", "https", "mailto"]` | Schemes a link may have, whether it is typed in the toolbar's link box, pasted or dropped. Any other link keeps its text and loses its `<a>` |
| `autofocus` | `boolean` | `false` | Take the keyboard focus when the editor is created |
| `tab` | `"focus" \| "indent"` | `"focus"` | What Tab does. `"focus"` moves to the next field, as in any form. `"indent"` types four spaces; Shift+Tab, or Escape and then Tab, leaves the editor |
| `readOnly` | `boolean` | `false` | Start read-only. See `setReadOnly` |
| `images` | `boolean` | `true` | `false`: a paste or drop keeps no picture |
| `fonts` | `boolean` | `true` | `false`: a paste or drop keeps no font family or size, so the text takes your page's font |
| `transformPaste` | `(html) => string` | none | Called with the HTML a paste or drop is about to insert, already cleaned. What it returns is inserted; `""` inserts nothing. Pasted plain text passes through it too, escaped |
| `onChange` | `(html) => void` | none | Called with the editor's HTML after a person changed it. See [Change events](#change-events) |

#### What constructing an editor does to the page

- The element becomes `contenteditable` and gets the class `wpe-editor` (plus `wpe-empty` while it shows nothing, and `wpe-readonly` while read-only).
- With `placeholder`, the element gets a `data-placeholder` attribute, unless it has one already.
- With `autofocus: true` the element takes the keyboard focus. With `tab: 'indent'` it handles the Tab key.
- With `toolbar`, a toolbar element is inserted as the element's **previous sibling**, so the element needs a parent. In a framework component, give the element a wrapper of its own.
- With `toolbar`, two listeners are added on `document` (`selectionchange`, `mousedown`).

`destroy()` undoes every one of these.

### Instance Methods

| Method | Returns | Description |
|--------|---------|-------------|
| `getHTML()` | `string` | The editor's HTML: the element's `innerHTML`, as it is |
| `setHTML(html)` | `void` | Replace the editor's HTML. The HTML is used as it is, **not cleaned**, and no `input` event or `onChange` call follows |
| `focus()` | `void` | Move the keyboard focus into the editor |
| `setReadOnly(boolean)` | `void` | While read-only the element is not editable, the toolbar's buttons are disabled, and paste and drop are ignored. `setHTML` still works. On an element with `role="textbox"`, `aria-readonly` follows |
| `destroy()` | `void` | Remove the toolbar and every event listener, and put the element back as the constructor found it. The content stays |

### Change events

The change event is the DOM `input` event on the editor element. It fires after typing, a paste, a drop, every toolbar action, and when a person comes back from the source view. `onChange(html)` is the same signal as a callback, with two conveniences: it hands you the HTML, and it is called once per change (a toolbar action can fire `input` twice).

Neither fires for `setHTML()`: the caller knows what it set. A component that mirrors the editor's content into its own state should therefore not expect an echo of its own `setHTML`, and should not call `setHTML` with content the editor just reported, because that moves the cursor.

### Toolbar

Pass `toolbar: true` and include `toolbar.css` (`dist/toolbar.css`, or `word-paste-editor/toolbar.css` from npm):

```html
<link rel="stylesheet" href="toolbar.css">
<div id="editor"></div>

<script src="word-cleaner.js"></script>
<script src="editor.js"></script>
<script>
  new WordPasteEditor('#editor', { toolbar: true });
</script>
```

The toolbar is inserted just before the editor element. To pick the buttons, pass their names in order, with `"|"` for a separator:

```js
new WordPasteEditor('#editor', {
  toolbar: ['bold', 'italic', 'underline', '|', 'bulletList', 'numberedList', '|', 'link', 'unlink'],
  linkSchemes: ['https', 'mailto']
});
```

| Button | Does |
|--------|------|
| `bold`, `italic`, `underline` | Toggle `<b>`, `<i>`, `<u>` |
| `color`, `highlight` | Text and highlight colour from a 30-colour palette or the native colour picker, as `<span style="color / background-color">` |
| `bulletList`, `numberedList` | Turn the selected lines into a `<ul>` or `<ol>`, or back. Numbers pasted from Word stay literal text; these buttons are for lists typed by hand |
| `alignLeft`, `alignCenter`, `alignRight`, `justify` | Set `text-align` on the paragraph |
| `link`, `unlink` | Insert, edit or remove a link |
| `clear` | Remove inline formatting |

Formatting uses `document.execCommand`, so every change fires the editor's `input` event, as typing does. The link box accepts only the schemes in `linkSchemes`, so `javascript:` links can't be entered. It adds `https://` to a bare domain, and `mailto:` to a bare email address when `mailto` is allowed. Toolbar buttons are `type="button"` and the popover inputs have no `name`, so a surrounding `<form>` is never submitted or sent extra fields. The buttons are disabled while the source view is showing and while the editor is read-only.

### Styling

Two stylesheets ship with the package. Use the ones you need.

| File | For |
|------|-----|
| `editor.css` | The `placeholder` option. Without it the placeholder is not drawn |
| `toolbar.css` | The toolbar |

The look of the editor element itself (border, padding, height, font) is yours: style the element as you would any other. So is the look of what is typed and pasted into it.

One thing to watch for is a CSS reset. A reset that sets `padding: 0` on every element takes away the indent of lists, and their bullets and numbers then hang out of the editor, cut off. Some resets (Tailwind's base styles, for one) remove the bullets and numbers altogether. Give them back where the editor is, and wherever you later show the HTML:

```css
.my-editor ul, .my-editor ol { padding-inline-start: 2em; }

/* only if your reset removes the markers too */
.my-editor ul { list-style: disc; }
.my-editor ol { list-style: decimal; }
```

Every colour of the toolbar is a custom property with the default as its fallback. To theme the toolbar, set them on `.wpe-toolbar` or on anything above it:

```css
.dark .wpe-toolbar {
  --wpe-bg: #1f2937;
  --wpe-fg: #e5e7eb;
  --wpe-border: #4b5563;
  --wpe-pop-bg: #111827;
  --wpe-pop-fg: #e5e7eb;
}
```

| Variable | Default | Used for |
|----------|---------|----------|
| `--wpe-bg` | `#f9fafb` | Toolbar background |
| `--wpe-fg` | `#374151` | Toolbar text and icons |
| `--wpe-border` | `#ccc`, `#d1d5db` | Borders: toolbar, separators, popovers, inputs |
| `--wpe-hover-bg` | `#e8f0f8` | A button under the pointer |
| `--wpe-active-bg` | `#dbe7f3` | A pressed button, or one whose popover is open |
| `--wpe-active-fg` | `#005596` | Text and icon of a hovered or pressed button |
| `--wpe-active-border` | `#a8c4df` | Border of a hovered or pressed button |
| `--wpe-focus-ring` | `#3b82f6` | Keyboard focus outline |
| `--wpe-pop-bg` | `#fff` | Popover background, and its buttons and inputs |
| `--wpe-pop-fg` | inherited | Popover text |
| `--wpe-pop-muted` | three quarters of the link box's text colour | The link box's placeholder. Follows `--wpe-pop-fg` by itself, so it stays readable on a dark popover. Set it yourself if your popover's text has a contrast of less than about 9:1: a lighter shade of such a text is too faint |
| `--wpe-primary-bg` | `#005596` | The popover's main button |
| `--wpe-primary-fg` | `#fff` | Its text |
| `--wpe-primary-hover-bg` | `#00467c` | The main button under the pointer |
| `--wpe-danger` | `#b91c1c` | Error text in the link popover |
| `--wpe-placeholder` | `#6b7280` | The placeholder (`editor.css`) |

The class names are part of the interface too:

| Class | On |
|-------|----|
| `wpe-editor`, `wpe-empty`, `wpe-readonly` | The editor element: always, while it shows nothing, while read-only |
| `wpe-toolbar` | The toolbar |
| `wpe-tb-btn`, `wpe-tb-<name>` | A toolbar button, and the button of that name (`wpe-tb-bold`). `is-active` while pressed |
| `wpe-tb-sep` | A separator |
| `wpe-tb-pop`, `wpe-tb-linkpop` | A popover, and the link popover |
| `wpe-tb-swatch`, `wpe-tb-textbtn`, `wpe-tb-primary`, `wpe-tb-err` | Inside a popover: a colour, a text button, the main button, the error line |

### Right-to-left

Set `dir` (and `lang`) on the editor element or on a parent, as for any text. The text, the placeholder and the toolbar's order follow it. `alignLeft` and `alignRight` mean left and right in every direction.

### `WordCleaner.clean(html, options)`

Takes a raw HTML string (e.g. from clipboard) and returns cleaned HTML with Word-specific markup removed and meaningful formatting preserved. Needs a browser (`DOMParser`).

| Option | Type | Default | Description |
|--------|------|---------|-------------|
| `images` | `boolean` | `true` | `false` drops `<img>`, and style values that load a picture, such as `background: url(...)` |
| `fonts` | `boolean` | `true` | `false` drops `font-family` and `font-size` |
| `linkSchemes` | `string[]` | `["http", "https", "mailto"]` | Schemes a link may have. A link with another scheme, or with none (a relative address, `#anchor`), loses its `<a>` and keeps its text |

The editor passes its own `images`, `fonts` and `linkSchemes` options on to the cleaner.

### `WordCleaner.isWordHTML(html)`

Returns `true` if the HTML appears to originate from Microsoft Word.

### What a paste keeps

Everything else is removed: a tag that is not listed is dropped and its content kept (scripts, styles and Word's XML are dropped whole), and an attribute or style property that is not listed is dropped.

| | Kept |
|-|------|
| Tags | `p` `br` `b` `strong` `i` `em` `u` `s` `strike` `sub` `sup` `span` `div` `a` `table` `thead` `tbody` `tfoot` `tr` `td` `th` `caption` `col` `colgroup` `ul` `ol` `li` `h1`–`h6` `blockquote` `pre` `code` `hr` `img` |
| Attributes | `style` `href` `src` `alt` `title` `colspan` `rowspan` `width` `height` `align` `valign` `border` `cellpadding` `cellspacing` `scope` |
| Style properties | `color` `background` `background-color` `font-family` `font-size` `font-weight` `font-style` `text-decoration` `text-decoration-line` `text-align` `vertical-align` `border` and its per-side, colour, width and style forms, `border-collapse` `width` `height` `min-width` `min-height` `padding` and its per-side forms, `margin-top` `margin-bottom` `list-style-type` `text-indent` `line-height` `white-space` |

`href` is kept only with an allowed scheme (`linkSchemes`). `src` is kept as it is, so a pasted image can point at another server: pass `images: false` if your readers' browsers should not fetch it.

`getHTML()` returns whatever is in the element. That is pasted content after this cleaning, plus what the browser's own editing produced while a person typed, plus anything `setHTML()` put there.

## Recipes

### React

A controlled component. The editor is created in an effect and destroyed in its cleanup, which makes StrictMode's double mount safe: `destroy()` leaves no toolbar and no listener behind.

```jsx
import { useEffect, useRef } from 'react';
import WordPasteEditor from 'word-paste-editor';
import 'word-paste-editor/editor.css';
import 'word-paste-editor/toolbar.css';

export default function RichTextEditor({ value, onChange, placeholder, readOnly = false }) {
  const host = useRef(null);
  const editor = useRef(null);
  const reported = useRef(value || '');   // the content as last given or last reported
  const changed = useRef(onChange);
  useEffect(() => { changed.current = onChange; }, [onChange]);

  useEffect(() => {
    const instance = new WordPasteEditor(host.current, {
      toolbar: true,
      placeholder,
      onChange: (html) => { reported.current = html; changed.current(html); },
    });
    instance.setHTML(reported.current);
    editor.current = instance;
    return () => { instance.destroy(); editor.current = null; };
  }, []);

  // Content from outside replaces what is shown. Content the component itself
  // reported does not come back in: setHTML would move the cursor.
  useEffect(() => {
    const html = value || '';
    if (html === reported.current || !editor.current) return;
    reported.current = html;
    editor.current.setHTML(html);
  }, [value]);

  useEffect(() => { editor.current?.setReadOnly(readOnly); }, [readOnly]);

  return (
    // The toolbar is inserted before the element: give it a parent of its own
    <div>
      <div ref={host} role="textbox" aria-multiline="true" />
    </div>
  );
}
```

Two things to keep in mind. The editor adds classes to the element, so do not change the element's `className` after it is mounted; style it through a constant class or its wrapper. And if you store the HTML, sanitise it on the server (see [Security](#security)).

### Driving the editor from a browser test

Setting `innerHTML` from a test tells your application nothing, because no event fires. Do what a person does instead:

```js
// Type: fires "input" like a keystroke
editorElement.focus();
document.execCommand('insertText', false, 'some text');

// Paste: the editor reads text/html from the event
const data = new DataTransfer();
data.setData('text/html', '<p>pasted <b>content</b></p>');
editorElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
```

## Demo

Open `editor.html` in a browser to see the editor in action — no build step required.

```bash
# Or use a local server:
npx serve .
```

## Building

To generate minified dist files:

```bash
npm install
npm run build
```

This produces:
- `dist/editor.js`, `dist/editor.min.js` — the editor, unminified and minified
- `dist/word-cleaner.js`, `dist/word-cleaner.min.js` — the cleaner, unminified and minified
- `dist/editor.css`, `dist/toolbar.css` — the stylesheets
- `dist/editor.d.ts`, `dist/word-cleaner.d.ts` — the type declarations

## Tests

```bash
npm test
```

The tests run in a real browser, because the editor needs one: `test/run.js` opens `test/index.html` in a headless Chrome or Edge that is already installed, with no extra dependency. You can also open `test/index.html` in any browser. Set `CHROME_PATH` if the browser is not in a usual place.

`test/fixtures.js` holds clipboard HTML as Word writes it, and `test/expected.js` holds what the cleaner must make of it. Together they are the contract for pasting from Word. See [AGENTS.md](AGENTS.md) before changing the cleaner.

## Browser Support

Works in all modern browsers (Chrome, Firefox, Edge, Safari). Uses only standard Web APIs: `DOMParser`, `contenteditable`, `Selection`/`Range`, `document.execCommand`.

## Upgrading from 1.x

Version 2 changes two defaults and nothing else. Creating an editor no longer takes the keyboard focus, and Tab moves on to the next field instead of typing four spaces. If your page relied on the old behaviour, pass `autofocus: true` and `tab: 'indent'`. If you already pass both options, nothing changes for you.

## Changes

See [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) © Hussein Al Bayati
