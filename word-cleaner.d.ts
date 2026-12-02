/**
 * Cleans HTML pasted from Microsoft Word (and other rich-text sources) while
 * keeping the formatting that matters: tables, cell colours, fonts, bold,
 * italic, underline, text colour, alignment, lists and images.
 *
 * It tidies. It is not a security boundary: sanitise the HTML again where it
 * is stored or shown to other people.
 */
declare const WordCleaner: {
  /**
   * Clean pasted HTML. Needs a DOM (`DOMParser`, `document`), so call it in a
   * browser. An empty or missing input gives `""`.
   */
  clean(html: string | null | undefined, options?: WordCleaner.CleanOptions): string;

  /** True when the HTML looks like it came from Microsoft Word. */
  isWordHTML(html: string): boolean;
};

declare namespace WordCleaner {
  interface CleanOptions {
    /**
     * `false` drops pictures: `<img>`, and style values that load one, such as
     * `background: url(...)`. Default `true`.
     */
    images?: boolean;

    /**
     * `false` drops `font-family` and `font-size`, so the text takes the font
     * of the page it is pasted into. Default `true`.
     */
    fonts?: boolean;

    /**
     * Schemes a link may have. A link with any other scheme, or with none (a
     * relative address, `#anchor`), loses its `<a>` and keeps its text.
     * Default `["http", "https", "mailto"]`.
     */
    linkSchemes?: string[];
  }
}

export = WordCleaner;
export as namespace WordCleaner;
