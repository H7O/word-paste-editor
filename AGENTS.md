# word-paste-editor: facts for AI agents

Short and factual. The first part is for an agent that embeds this package in an application.
The second part is for an agent that changes the package itself. The README has the same facts
with examples.

## Using the package

A `contenteditable` editor (`editor.js`) and an HTML cleaner (`word-cleaner.js`). Plain
JavaScript, UMD, no dependency. Its purpose is to take a paste from Microsoft Word and keep
tables, colours, alignment and lists while dropping Word's clutter.

```js
import WordPasteEditor from 'word-paste-editor';       // the editor (a class: use `new`)
import WordCleaner from 'word-paste-editor/cleaner';   // the cleaner alone
import 'word-paste-editor/editor.css';                 // needed for the placeholder option
import 'word-paste-editor/toolbar.css';                // needed for the toolbar option
```

Type declarations ship in the package (`dist/editor.d.ts`). Importing either module touches no
DOM. Constructing an editor and calling `WordCleaner.clean` need a browser.

### Side effects of `new WordPasteEditor(element, options)`

- Sets `contenteditable="true"` on the element and adds the class `wpe-editor`. Keeps the class
  `wpe-empty` on it while it shows nothing, and `wpe-readonly` while read-only.
- With `placeholder`: sets `data-placeholder`, unless the element has one. It is drawn only if
  `editor.css` is loaded.
- Takes the keyboard focus only with `autofocus: true`. (With several editors on a page, the
  last one constructed then ends up focused, and the page scrolls to it.)
- Handles Tab only with `tab: 'indent'`: Tab then types four spaces. Shift+Tab, or Escape and
  then Tab, still leaves the editor.
- With `toolbar`: inserts the toolbar as the element's **previous sibling**. The element needs a
  parent, and a framework component should render a wrapper around the element. Adds two
  listeners on `document` (`selectionchange`, `mousedown`).
- Adds listeners on the element: `paste`, `dragstart`, `drop`, `dragover`, `input`, and
  `keydown` with `tab: 'indent'`.

`destroy()` removes the toolbar and every listener, removes the classes, and sets
`contenteditable`, `data-placeholder` and `aria-readonly` back to what they were before the
constructor ran. The content stays. Create, destroy, create on one element is safe (React
StrictMode).

**Version 1.x had the opposite defaults: `autofocus: true` and `tab: 'indent'`.** Check which
major version is installed before relying on either. Passing both options explicitly works the
same in 1.2 and in 2.

### Options and defaults

| Option | Default | Notes |
|---|---|---|
| `sourceView`, `sourceToggle` | none | A textarea and a button for the HTML source view |
| `placeholder` | none | Needs `editor.css` |
| `toolbar` | `false` | `true`, or button names with `'|'` as a separator. Needs `toolbar.css` |
| `linkSchemes` | `['http','https','mailto']` | For links typed in the link box, pasted or dropped |
| `autofocus` | `false` | `true` in 1.x |
| `tab` | `'focus'` | or `'indent'`, which was the default in 1.x |
| `readOnly` | `false` | |
| `images` | `true` | `false`: a paste or drop keeps no picture |
| `fonts` | `true` | `false`: a paste or drop keeps no font family or size |
| `transformPaste` | none | `(html) => html`, after cleaning, before insertion. `''` inserts nothing |
| `onChange` | none | `(html) => void` |

Toolbar buttons: `bold` `italic` `underline` `color` `highlight` `bulletList` `numberedList`
`alignLeft` `alignCenter` `alignRight` `justify` `link` `unlink` `clear`.

Methods: `getHTML()`, `setHTML(html)`, `focus()`, `setReadOnly(boolean)`, `destroy()`.
Static: `WordPasteEditor.WordCleaner`.

### Events

- The change event is the DOM `input` event on the element. It fires after typing, paste, drop,
  toolbar actions and a return from the source view.
- `onChange(html)` is the same signal, called once per change.
- **`setHTML()` fires neither.** Do not wait for an echo of your own `setHTML`, and do not call
  `setHTML` with content the editor just reported (it moves the cursor).
- `transformPaste` sees every HTML paste and drop after cleaning, and pasted plain text after
  escaping. A plain-text drop and a picture-only paste are left to the browser and do not pass
  through it; `images: false` refuses the picture-only ones.
- Text dragged from one place in the editor to another is moved by the browser itself. It is
  not cleaned again and does not pass through `transformPaste`; `input` and `onChange` fire.

### The HTML contract

`getHTML()` is the element's `innerHTML`: pasted content after cleaning, plus whatever the
browser's editing produced, plus whatever `setHTML()` put in. `setHTML()` and the source view
do not clean.

A paste keeps these and nothing else (lists in `word-cleaner.js`: `ALLOW_TAGS`, `ALLOW_ATTRS`,
`KEEP_PROPS`):

- Tags: `p br b strong i em u s strike sub sup span div a table thead tbody tfoot tr td th
  caption col colgroup ul ol li h1-h6 blockquote pre code hr img`
- Attributes: `style href src alt title colspan rowspan width height align valign border
  cellpadding cellspacing scope`
- Style properties: colours, backgrounds, font family, size, weight and style, text decoration,
  alignment, borders, width and height, padding, top and bottom margin, `list-style-type`,
  `text-indent`, `line-height`, `white-space`
- A link only with a scheme in `linkSchemes`. A link with another scheme, a relative link, a
  `#anchor` and an `<a>` without `href` lose the `<a>` and keep their text.

Word's numbered lists do **not** become `<ol>`. Each item is a paragraph that starts with the
number Word showed, as text (`1.`, `2.1`, `(a)`), because Word's numbering cannot be reproduced
by a browser's own. Word's bullets become nested `<ul>`.

### Security

The cleaner tidies. **It is not a security boundary.** It drops scripts, event-handler
attributes, unknown tags and links with a scheme that is not allowed, but it runs in the
writer's own browser and `setHTML()` bypasses it. An application that stores the HTML or shows
it to other people must sanitise it where it is trusted: on the server, or where it is rendered.
`transformPaste` is the place to run an allow-list of your own on what a person pastes, so that
what they see is what will be saved.

### Other facts

- The toolbar's buttons are `type="button"` and its inputs have no `name`: a surrounding
  `<form>` is never submitted by them and receives no extra field.
- The look of the content is the page's. A CSS reset that zeroes the padding of every element
  leaves lists in the editor without their indent, so bullets and numbers are cut off at its
  edge, and Tailwind's base styles remove them altogether. Restore `padding-inline-start` (and
  `list-style` if needed) for `ul` and `ol` inside the editor. `editor.css` does not do this.
- Right-to-left: put `dir` and `lang` on the element or a parent. Text, placeholder and toolbar
  order follow. `alignLeft` and `alignRight` are physical: left stays left.
- React: the editor adds classes to the element, so keep the element's `className` constant.
  A recipe for a controlled component is in the README.
- Browser tests: after focusing the element, `document.execCommand('insertText', false, 'x')`
  types as a person does and fires `input`. A paste is a `ClipboardEvent('paste')` whose
  `clipboardData` is a `DataTransfer` holding `text/html`. Setting `innerHTML` fires nothing.

## Changing the package

- **Run `npm test` before and after.** It needs Chrome or Edge on the machine and nothing else
  (`test/run.js` drives it headless; `CHROME_PATH` names it if it is somewhere unusual).
  Opening `test/index.html` in a browser runs the same tests.
- **The Word paste is the product.** `test/fixtures.js` is clipboard HTML as Word writes it,
  and `test/expected.js` is what `WordCleaner.clean` must make of it, byte for byte. If a
  change alters that output on purpose, run `npm run test:record` and read the diff of
  `test/expected.js` line by line before keeping it. Never re-record to make a failure go away.
- The list conversion (`convertLists`, `findListMarker`, `findMarkerStyle`, `dropHangingIndent`,
  `buildNestedList`, `parseListDefinitions` in `word-cleaner.js`) covers cases that are easy to
  break and hard to see: list definitions read from Word's `<style>` block, markers with and
  without conditional comments, numbering that continues after other paragraphs, serial-number
  columns where every table cell is a one-item list. Add a fixture before touching it.
- `cleanNode` must reach every node. A tag that is unwrapped still has to have its children
  cleaned (`unwrapAndClean`); skipping that once let event handlers through.
- Keep it dependency-free, ES5 syntax, UMD. `editor.js` and `word-cleaner.js` are shipped as
  they are and also minified into `dist/` by `npm run build`. `dist/` is not in git;
  `prepublishOnly` runs the tests and the build.
- Toolbar edits made straight in the DOM must call `dispatchInput`, so that `input` and
  `onChange` stay reliable.
- A new option goes in five places: `editor.js` (code and the comment at the top),
  `editor.d.ts`, the README's tables, this file, and a test.
- A change of a default is a breaking change: it waits for a major version and is announced in
  `CHANGELOG.md` first.
