/*
 * What WordCleaner.clean must make of each fixture in fixtures.js, with the
 * default options. Recorded from the cleaner's own output and read through
 * by hand: this file is the contract for pasting from Word.
 *
 * After a change that is meant to alter the output, run "npm run test:record"
 * and read the diff of this file line by line before keeping it.
 */
window.WPE_EXPECTED = {
  numberedList: [
    "<p>Steps for the release:</p>",
    "",
    "<p>1. Collect the requirements</p>",
    "",
    "<p>2. Agree on the scope</p>",
    "",
    "<p style=\"padding-left: 0.25in\">(a) With the client</p>",
    "",
    "<p style=\"padding-left: 0.25in\">(b) With the <b>delivery</b> team</p>",
    "",
    "<p>3. Write the plan</p>",
    "",
    "<p>A note between two parts of the same list.</p>",
    "",
    "<p>4. Sign off</p>"
  ].join("\n"),

  multiLevelNumbers: [
    "<p>1 Definitions</p>",
    "",
    "<p style=\"padding-left: 0.25in\">1.1 “Supplier” means the party named in the schedule.</p>",
    "",
    "<p style=\"padding-left: 0.25in\">1.2 “Goods” means the items listed below.</p>",
    "",
    "<p><span style=\"color: #C00000\">2</span> <b><span style=\"color: #C00000\">Payment</span></b></p>",
    "",
    "<p style=\"padding-left: 0.25in\">2.1 Within thirty days.</p>"
  ].join("\n"),

  bullets: [
    "<ul><li>Apples</li><li>Pears, <i>when in season</i><ul><li>Conference<ul><li>From the north orchard</li></ul></li><li>Williams</li></ul></li><li>Plums</li></ul>",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "",
    "<p>After the list.</p>"
  ].join("\n"),

  mixedLists: [
    "<p>1. First</p>",
    "",
    "<p>2. Second</p>",
    "",
    "<ul><li>A point</li><li>Another point</li></ul>"
  ].join("\n"),

  listsWithoutDefinitions: [
    "<ul><li>Bullet in the Symbol font</li><li>Bullet as a plain character</li></ul>",
    "",
    "",
    "",
    "<p>Then numbers:</p>",
    "",
    "<p>1. One</p>",
    "",
    "<p>iv. Four, in roman numerals</p>"
  ].join("\n"),

  listsWithoutComments: [
    "<p>1. Numbered, comments gone</p>",
    "",
    "<p>2. Second</p>",
    "",
    "<ul><li>Bulleted, comments gone</li></ul>"
  ].join("\n"),

  listsFromSavedHtml: [
    "<p>1. Saved as a web page</p>",
    "",
    "<p>2. And its second item</p>",
    "",
    "<ul><li>A bullet from the same file</li></ul>"
  ].join("\n"),

  numberedHeadings: [
    "<h1>1 Introduction</h1>",
    "",
    "<p>Some text under the first heading.</p>",
    "",
    "<h1>2 Scope</h1>"
  ].join("\n"),

  tableWithSerialNumbers: [
    "<table border=\"1\" cellspacing=\"0\" cellpadding=\"0\" style=\"border-collapse: collapse; border: none\">",
    " <tbody><tr>",
    "  <td width=\"48\" valign=\"top\" style=\"width: 35.75pt; border: solid windowtext 1.0pt; background: #D9E2F3; padding: 0in 5.4pt 0in 5.4pt; background-color: #D9E2F3\">",
    "  <p align=\"center\" style=\"text-align: center\"><b>No.</b></p>",
    "  </td>",
    "  <td width=\"240\" valign=\"top\" style=\"width: 180.0pt; border: solid windowtext 1.0pt; border-left: none; background: #D9E2F3; padding: 0in 5.4pt 0in 5.4pt; background-color: #D9E2F3\">",
    "  <p><b>Item</b></p>",
    "  </td>",
    "  <td width=\"96\" valign=\"top\" style=\"width: 72.0pt; border: solid windowtext 1.0pt; border-left: none; background: #D9E2F3; padding: 0in 5.4pt 0in 5.4pt; background-color: #D9E2F3\">",
    "  <p align=\"right\" style=\"text-align: right\"><b>Amount</b></p>",
    "  </td>",
    " </tr>",
    " <tr>",
    "  <td width=\"48\" valign=\"top\" style=\"width: 35.75pt; border: solid windowtext 1.0pt; border-top: none; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p align=\"center\" style=\"text-align: center\">1.</p>",
    "  </td>",
    "  <td width=\"240\" valign=\"top\" style=\"width: 180pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p>Paper, A4</p>",
    "  </td>",
    "  <td width=\"96\" valign=\"top\" style=\"width: 72pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p>12.50</p>",
    "  </td>",
    " </tr>",
    " <tr>",
    "  <td width=\"48\" valign=\"top\" style=\"width: 35.75pt; border: solid windowtext 1.0pt; border-top: none; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p align=\"center\" style=\"text-align: center\">2.</p>",
    "  </td>",
    "  <td width=\"240\" valign=\"top\" style=\"width: 180pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p>Toner, <span style=\"color: red\">urgent</span></p>",
    "  </td>",
    "  <td width=\"96\" valign=\"top\" style=\"width: 72pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p>80.00</p>",
    "  </td>",
    " </tr>",
    " <tr>",
    "  <td width=\"48\" valign=\"top\" style=\"width: 35.75pt; border: solid windowtext 1.0pt; border-top: none; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p align=\"center\" style=\"text-align: center\">3.</p>",
    "  </td>",
    "  <td width=\"240\" valign=\"top\" style=\"width: 180pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; padding: 0in 5.4pt 0in 5.4pt\">",
    "  <p>Folders</p>",
    "  </td>",
    "  <td width=\"96\" valign=\"top\" style=\"width: 72.0pt; border-top: none; border-left: none; border-bottom: solid windowtext 1.0pt; border-right: solid windowtext 1.0pt; background: yellow; padding: 0in 5.4pt 0in 5.4pt; background-color: yellow\">",
    "  <p>4.20</p>",
    "  </td>",
    " </tr>",
    "</tbody></table>"
  ].join("\n"),

  paragraphBorder: [
    "<p>Above the line.</p>",
    "",
    "<div style=\"border: none; border-bottom: solid windowtext 1.0pt; padding: 0in 0in 1.0pt 0in\">",
    "",
    "<p style=\"border: none; padding: 0in\">First paragraph inside the border.</p>",
    "",
    "<p style=\"border: none; padding: 0in\">Second paragraph inside the border.</p>",
    "",
    "</div>",
    "",
    "<p>Below the line.</p>"
  ].join("\n"),

  formatting: [
    "<p align=\"center\" style=\"text-align: center\"><span style=\"font-size: 20.0pt; font-family: Cambria, serif; color: #1F3864\">Quarterly",
    "report</span></p>",
    "",
    "<br>",
    "",
    "<p><b>Bold</b>, <i>italic</i>, <u>underlined</u>, <s>struck</s>,",
    "x<sup>2</sup> and H<sub>2</sub>O. <span style=\"color: red\">Red text</span> and <span style=\"background: yellow; background-color: yellow\">highlighted text</span> and <span style=\"font-size: 14.0pt; line-height: 107%; font-family: &quot;Times New Roman&quot;, serif\">a serif run</span>.</p>",
    "",
    "<p align=\"right\" style=\"text-align: right\"><span style=\"color: #00B050; font-family: Arial; font-size: 14pt\">An",
    "old font tag</span></p>",
    "",
    "<p style=\"text-align: justify\">See <a href=\"https://example.com/report?year=2026&amp;q=3\">the full report</a> for details.</p>",
    "",
    "<br>",
    "",
    "<br>",
    "",
    "<p><img width=\"160\" height=\"80\" src=\"https://example.com/chart.png\" alt=\"Chart of the quarter\"></p>",
    "",
    "<p>The end.</p>"
  ].join("\n"),

  links: [
    "<p>Web: <a href=\"https://example.com/a\">secure</a> and <a href=\"HTTP://example.com/b\">plain</a>.</p>",
    "",
    "<p>Mail: <a href=\"mailto:someone@example.com\">someone@example.com</a>.</p>",
    "",
    "<p>Script: click <b>me</b>, and me, and me.</p>",
    "",
    "<p>Data: a page.",
    "File: notes.</p>",
    "",
    "<p>A bookmarked heading,",
    "a table of contents entry Chapter 1 and a relative link elsewhere.</p>"
  ].join("\n"),

  googleDocs: [
    "<b style=\"font-weight: normal\"><h2 style=\"line-height: 1.38; margin-top: 18pt; margin-bottom: 6pt\"><span style=\"font-size: 16pt; font-family: Arial, sans-serif; color: #000000; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre-wrap\">Meeting notes</span></h2><p style=\"line-height: 1.38; margin-top: 0pt; margin-bottom: 0pt\"><span style=\"font-size: 11pt; font-family: Arial, sans-serif; color: #000000; font-weight: 700; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre-wrap\">Decisions</span><span style=\"font-size: 11pt; font-family: Arial, sans-serif; color: #000000; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre-wrap\"> taken on Monday, see </span><a href=\"https://example.com/minutes\" style=\"text-decoration: none\"><span style=\"font-size: 11pt; font-family: Arial, sans-serif; color: #1155cc; font-weight: 400; font-style: normal; text-decoration: underline; vertical-align: baseline; white-space: pre-wrap\">the minutes</span></a></p><ul style=\"margin-top: 0; margin-bottom: 0\"><li style=\"list-style-type: disc; font-size: 11pt; font-family: Arial, sans-serif; color: #000000; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre\"><p style=\"line-height: 1.38; margin-top: 0pt; margin-bottom: 0pt\"><span style=\"font-size: 11pt; font-family: Arial, sans-serif; color: #000000; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre-wrap\">Ship on Friday</span></p></li><li style=\"list-style-type: disc; font-size: 11pt; font-family: Arial, sans-serif; color: #000000; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre\"><p style=\"line-height: 1.38; margin-top: 0pt; margin-bottom: 0pt\"><span style=\"font-size: 11pt; font-family: Arial, sans-serif; color: #000000; background-color: #ffff00; font-weight: 400; font-style: normal; text-decoration: none; vertical-align: baseline; white-space: pre-wrap\">Tell the client</span></p></li></ul></b>"
  ].join("\n"),

  webPage: [
    "<div>",
    "<h3 style=\"color: #333\">Offer</h3>",
    "",
    "",
    "<p>Text with <strong>strong</strong> and <em>emphasis</em> and <code>code</code>.</p>",
    "<img src=\"https://example.com/pic.jpg\" alt=\"A picture\" width=\"40\">",
    "",
    "",
    "Send",
    "<a href=\"https://example.com/more\">More</a>",
    "<p style=\"background: url(https://example.com/bg.png) no-repeat; color: green\">Styled</p>",
    "</div>"
  ].join("\n")
};
