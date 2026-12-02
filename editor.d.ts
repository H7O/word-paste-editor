import WordCleaner = require("./word-cleaner");

/**
 * A minimal contenteditable HTML editor that cleans what is pasted from
 * Microsoft Word.
 *
 * Constructing one changes the element: it becomes `contenteditable`, gets the
 * class `wpe-editor`, and by default takes the keyboard focus (see
 * `autofocus`). With `toolbar`, a toolbar element is inserted as the
 * element's previous sibling. `destroy()` undoes all of it.
 */
declare class WordPasteEditor {
  /**
   * @param element The element to edit in, or a CSS selector for it.
   * @throws When the element is not found.
   */
  constructor(element: string | HTMLElement, options?: WordPasteEditor.Options);

  /** The editor's HTML: the element's `innerHTML`, as it is. */
  getHTML(): string;

  /**
   * Replace the editor's HTML. The HTML is used as it is, not cleaned, and no
   * `input` event or `onChange` call follows.
   */
  setHTML(html: string): void;

  /** Move the keyboard focus into the editor. */
  focus(): void;

  /**
   * Make the editor read-only, or editable again. While read-only the element
   * is not editable, the toolbar's buttons are disabled, and paste and drop
   * are ignored. `setHTML` still works.
   */
  setReadOnly(readOnly: boolean): void;

  /**
   * Remove the toolbar and every event listener, and put the element back as
   * the constructor found it. The content stays.
   */
  destroy(): void;

  /** The cleaner, for use without the editor. */
  static WordCleaner: typeof WordCleaner;
}

declare namespace WordPasteEditor {
  type ToolbarButton =
    | "bold" | "italic" | "underline"
    | "color" | "highlight"
    | "bulletList" | "numberedList"
    | "alignLeft" | "alignCenter" | "alignRight" | "justify"
    | "link" | "unlink"
    | "clear";

  interface Options {
    /** Textarea (or selector) that shows the HTML source. Needs `sourceToggle`. */
    sourceView?: string | HTMLElement;

    /** Button (or selector) that switches between the editor and the source view. */
    sourceToggle?: string | HTMLElement;

    /** Text shown while the editor is empty. Needs `editor.css`. */
    placeholder?: string;

    /**
     * Show a formatting toolbar just before the element: `true` for every
     * button, or the button names in order, with `"|"` for a separator.
     * Needs `toolbar.css`. Default: no toolbar.
     */
    toolbar?: boolean | Array<ToolbarButton | "|">;

    /**
     * Schemes a link may have, whether it is typed in the toolbar's link box,
     * pasted or dropped. Default `["http", "https", "mailto"]`.
     */
    linkSchemes?: string[];

    /**
     * Take the keyboard focus when the editor is created. Default `true`.
     * In 2.0 the default becomes `false`: pass it explicitly.
     */
    autofocus?: boolean;

    /**
     * What the Tab key does. `"indent"` types four spaces; Shift+Tab, or
     * Escape and then Tab, leaves the editor. `"focus"` moves to the next
     * field, as in any form. Default `"indent"`. In 2.0 the default becomes
     * `"focus"`: pass it explicitly.
     */
    tab?: "indent" | "focus";

    /** Start read-only. See `setReadOnly`. Default `false`. */
    readOnly?: boolean;

    /** `false`: a paste or a drop keeps no picture. Default `true`. */
    images?: boolean;

    /** `false`: a paste or a drop keeps no font family or size. Default `true`. */
    fonts?: boolean;

    /**
     * Called with the HTML a paste or a drop is about to insert, already
     * cleaned (pasted plain text arrives escaped). What it returns is
     * inserted; `""` inserts nothing.
     */
    transformPaste?: (html: string) => string;

    /**
     * Called with the editor's HTML after a person changed it: typing, paste,
     * drop, the toolbar, or an edit in the source view. Once per change. Not
     * called for `setHTML`.
     */
    onChange?: (html: string) => void;
  }
}

export = WordPasteEditor;
export as namespace WordPasteEditor;
