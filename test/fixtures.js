/*
 * Clipboard HTML as Microsoft Word writes it, for the cleaner's tests.
 *
 * Hand-written after Word's real output: the same wrappers, classes, mso-*
 * properties and list markers, with invented text. Each fixture is one thing
 * Word does that the cleaner has to get right. What the cleaner must make of
 * them is in expected.js.
 */
(function () {
  "use strict";

  // What Word puts before the copied fragment. The list definitions in the
  // <style> block say which list levels are bulleted.
  var HEAD = [
    '<html xmlns:v="urn:schemas-microsoft-com:vml"',
    'xmlns:o="urn:schemas-microsoft-com:office:office"',
    'xmlns:w="urn:schemas-microsoft-com:office:word"',
    'xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"',
    'xmlns="http://www.w3.org/TR/REC-html40">',
    "",
    "<head>",
    '<meta http-equiv=Content-Type content="text/html; charset=utf-8">',
    "<meta name=ProgId content=Word.Document>",
    '<meta name=Generator content="Microsoft Word 15">',
    '<meta name=Originator content="Microsoft Word 15">',
    "<!--[if gte mso 9]><xml>",
    " <w:WordDocument>",
    "  <w:View>Normal</w:View>",
    "  <w:Zoom>0</w:Zoom>",
    " </w:WordDocument>",
    "</xml><![endif]-->",
    "<style>",
    "<!--",
    " /* Font Definitions */",
    " @font-face",
    "\t{font-family:Wingdings;",
    "\tpanose-1:5 0 0 0 0 0 0 0 0 0;}",
    " /* Style Definitions */",
    " p.MsoNormal, li.MsoNormal, div.MsoNormal",
    "\t{mso-style-unhide:no;",
    "\tmargin:0in;",
    "\tfont-size:11.0pt;",
    '\tfont-family:"Calibri",sans-serif;}',
    " /* List Definitions */",
    " @list l0",
    "\t{mso-list-id:101;",
    "\tmso-list-type:hybrid;}",
    "@list l0:level1",
    "\t{mso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;}",
    "@list l0:level2",
    "\t{mso-level-number-format:alpha-lower;",
    '\tmso-level-text:"\\(%2\\)";',
    "\tmso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;}",
    "@list l1",
    "\t{mso-list-id:102;",
    "\tmso-list-type:hybrid;}",
    "@list l1:level1",
    "\t{mso-level-number-format:bullet;",
    "\tmso-level-text:\\F0B7;",
    "\tmso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;",
    "\tfont-family:Symbol;}",
    "@list l1:level2",
    "\t{mso-level-number-format:bullet;",
    "\tmso-level-text:o;",
    "\tmso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;",
    '\tfont-family:"Courier New";}',
    "@list l1:level3",
    "\t{mso-level-number-format:bullet;",
    "\tmso-level-text:\\F0A7;",
    "\tmso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;",
    "\tfont-family:Wingdings;}",
    "@list l2",
    "\t{mso-list-id:103;",
    "\tmso-list-type:hybrid;}",
    "@list l2:level1",
    "\t{mso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;}",
    "@list l3",
    "\t{mso-list-id:104;",
    "\tmso-list-type:multilevel;}",
    "@list l3:level1",
    "\t{mso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.25in;}",
    "@list l3:level2",
    '\t{mso-level-text:"%1\\.%2";',
    "\tmso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.3in;}",
    "@list l4",
    "\t{mso-list-id:105;",
    "\tmso-list-type:multilevel;}",
    "@list l4:level1",
    "\t{mso-level-tab-stop:none;",
    "\tmso-level-number-position:left;",
    "\ttext-indent:-.3in;}",
    "ol",
    "\t{margin-bottom:0in;}",
    "ul",
    "\t{margin-bottom:0in;}",
    "-->",
    "</style>",
    "</head>",
    "",
    "<body lang=EN-US style='tab-interval:.5in;word-wrap:break-word'>",
    "<!--StartFragment-->",
    ""
  ].join("\n");

  var TAIL = "\n<!--EndFragment-->\n</body>\n\n</html>\n";

  function word(lines) {
    return HEAD + lines.join("\n") + TAIL;
  }

  /** The padding Word puts between a number or bullet and the text. */
  function gap(n) {
    var s = "";
    for (var i = 0; i < n; i++) s += "&nbsp;";
    return "<span style='font:7.0pt \"Times New Roman\"'>" + s + "\n</span>";
  }

  /** A numbered paragraph the way Word copies it. */
  function numbered(cls, style, marker, text) {
    return (
      "<p class=" + cls + " style='" + style + "'><![if !supportLists]><span\n" +
      "style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span\n" +
      "style='mso-list:Ignore'>" + marker + gap(6) + "</span></span><![endif]>" + text + "<o:p></o:p></p>\n"
    );
  }

  /** A bulleted paragraph the way Word copies it. */
  function bulleted(cls, style, font, marker, text) {
    return (
      "<p class=" + cls + " style='" + style + "'><![if !supportLists]><span\n" +
      "style='font-family:" + font + ";mso-fareast-font-family:" + font + ";mso-bidi-font-family:\n" +
      font + "'><span style='mso-list:Ignore'>" + marker + gap(8) + "</span></span><![endif]>" + text + "<o:p></o:p></p>\n"
    );
  }

  var F = {};

  // A numbered list, a second level numbered (a), (b), a paragraph that
  // interrupts the list, and the numbering going on after it.
  F.numberedList = word([
    "<p class=MsoNormal>Steps for the release:<o:p></o:p></p>",
    "",
    numbered("MsoListParagraphCxSpFirst", "text-indent:-.25in;mso-list:l0 level1 lfo1", "1.", "Collect the requirements"),
    numbered("MsoListParagraphCxSpMiddle", "text-indent:-.25in;mso-list:l0 level1 lfo1", "2.", "Agree on the scope"),
    numbered("MsoListParagraphCxSpMiddle", "margin-left:1.0in;mso-add-space:\nauto;text-indent:-.25in;mso-list:l0 level2 lfo1", "(a)", "With the client"),
    numbered("MsoListParagraphCxSpMiddle", "margin-left:1.0in;mso-add-space:\nauto;text-indent:-.25in;mso-list:l0 level2 lfo1", "(b)", "With the <b>delivery</b> team"),
    numbered("MsoListParagraphCxSpLast", "text-indent:-.25in;mso-list:l0 level1 lfo1", "3.", "Write the plan"),
    "<p class=MsoNormal>A note between two parts of the same list.<o:p></o:p></p>",
    "",
    numbered("MsoListParagraph", "text-indent:-.25in;mso-list:l0 level1 lfo1", "4.", "Sign off")
  ]);

  // Legal-style numbering: 1, 1.1, 1.2, 2, 2.1. One marker is coloured.
  F.multiLevelNumbers = word([
    numbered("MsoListParagraphCxSpFirst", "margin-left:.25in;mso-add-space:auto;\ntext-indent:-.25in;mso-list:l3 level1 lfo4", "1", "Definitions"),
    numbered("MsoListParagraphCxSpMiddle", "margin-left:.55in;mso-add-space:auto;\ntext-indent:-.3in;mso-list:l3 level2 lfo4", "1.1", "&#8220;Supplier&#8221; means the party named in the schedule."),
    numbered("MsoListParagraphCxSpMiddle", "margin-left:.55in;mso-add-space:auto;\ntext-indent:-.3in;mso-list:l3 level2 lfo4", "1.2", "&#8220;Goods&#8221; means the items listed below."),
    "<p class=MsoListParagraphCxSpMiddle style='margin-left:.25in;mso-add-space:auto;",
    "text-indent:-.25in;mso-list:l3 level1 lfo4'><![if !supportLists]><b><span",
    "style='color:#C00000;mso-bidi-font-family:Calibri'><span style='mso-list:Ignore'>2" + gap(6) + "</span></span></b><![endif]><b><span",
    "style='color:#C00000'>Payment</span></b><o:p></o:p></p>",
    "",
    numbered("MsoListParagraphCxSpLast", "margin-left:.55in;mso-add-space:auto;\ntext-indent:-.3in;mso-list:l3 level2 lfo4", "2.1", "Within thirty days.")
  ]);

  // Bullets on three levels, each in the symbol font Word uses for it.
  F.bullets = word([
    bulleted("MsoListParagraphCxSpFirst", "text-indent:-.25in;mso-list:l1 level1 lfo2", "Symbol", "&middot;", "Apples"),
    bulleted("MsoListParagraphCxSpMiddle", "text-indent:-.25in;mso-list:l1 level1 lfo2", "Symbol", "&middot;", "Pears, <i>when in season</i>"),
    bulleted("MsoListParagraphCxSpMiddle", "margin-left:1.0in;mso-add-space:\nauto;text-indent:-.25in;mso-list:l1 level2 lfo2", '"Courier New"', "o", "Conference"),
    bulleted("MsoListParagraphCxSpMiddle", "margin-left:1.5in;mso-add-space:\nauto;text-indent:-.25in;mso-list:l1 level3 lfo2", "Wingdings", "&sect;", "From the north orchard"),
    bulleted("MsoListParagraphCxSpMiddle", "margin-left:1.0in;mso-add-space:\nauto;text-indent:-.25in;mso-list:l1 level2 lfo2", '"Courier New"', "o", "Williams"),
    bulleted("MsoListParagraphCxSpLast", "text-indent:-.25in;mso-list:l1 level1 lfo2", "Symbol", "&middot;", "Plums"),
    "<p class=MsoNormal>After the list.<o:p></o:p></p>"
  ]);

  // A numbered list and a bulleted list in one paste, nothing between them.
  F.mixedLists = word([
    numbered("MsoListParagraphCxSpFirst", "text-indent:-.25in;mso-list:l0 level1 lfo1", "1.", "First"),
    numbered("MsoListParagraphCxSpLast", "text-indent:-.25in;mso-list:l0 level1 lfo1", "2.", "Second"),
    bulleted("MsoListParagraphCxSpFirst", "text-indent:-.25in;mso-list:l1 level1 lfo2", "Symbol", "&middot;", "A point"),
    bulleted("MsoListParagraphCxSpLast", "text-indent:-.25in;mso-list:l1 level1 lfo2", "Symbol", "&middot;", "Another point")
  ]);

  // The fragment alone, without Word's <head>: no list definitions to read,
  // so bullets are told from numbers by the marker itself.
  F.listsWithoutDefinitions = [
    "<p class=MsoListParagraphCxSpFirst style='text-indent:-.25in;mso-list:l1 level1 lfo2'><![if !supportLists]><span",
    "style='font-family:Symbol;mso-fareast-font-family:Symbol;mso-bidi-font-family:",
    "Symbol'><span style='mso-list:Ignore'>&middot;" + gap(8) + "</span></span><![endif]>Bullet in the Symbol font<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraphCxSpLast style='text-indent:-.25in;mso-list:l1 level1 lfo2'><![if !supportLists]><span",
    "style='mso-list:Ignore'>&bull;" + gap(8) + "</span><![endif]>Bullet as a plain character<o:p></o:p></p>",
    "",
    "<p class=MsoNormal>Then numbers:<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraphCxSpFirst style='text-indent:-.25in;mso-list:l0 level1 lfo1'><![if !supportLists]><span",
    "style='mso-list:Ignore'>1." + gap(6) + "</span><![endif]>One<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraphCxSpLast style='text-indent:-.25in;mso-list:l0 level1 lfo1'><![if !supportLists]><span",
    "style='mso-list:Ignore'>iv." + gap(6) + "</span><![endif]>Four, in roman numerals<o:p></o:p></p>"
  ].join("\n");

  // The same markers after something on the way removed Word's conditional
  // comments: only <span style="mso-list:Ignore"> is left to find them by.
  F.listsWithoutComments = word([
    "<p class=MsoListParagraphCxSpFirst style='text-indent:-.25in;mso-list:l0 level1 lfo1'><span",
    "style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span",
    "style='mso-list:Ignore'>1." + gap(6) + "</span></span>Numbered, comments gone<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraphCxSpLast style='text-indent:-.25in;mso-list:l0 level1 lfo1'><span",
    "style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span",
    "style='mso-list:Ignore'>2." + gap(6) + "</span></span>Second<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraph style='text-indent:-.25in;mso-list:l1 level1 lfo2'><span",
    "style='font-family:Symbol;mso-fareast-font-family:Symbol;mso-bidi-font-family:",
    "Symbol'><span style='mso-list:Ignore'>&middot;" + gap(8) + "</span></span>Bulleted, comments gone<o:p></o:p></p>"
  ]);

  // Word's "Save as web page" and Outlook write the markers inside real
  // comments: <!--[if !supportLists]--> ... <!--[endif]-->.
  F.listsFromSavedHtml = word([
    "<p class=MsoListParagraphCxSpFirst style='text-indent:-.25in;mso-list:l0 level1 lfo1'><!--[if !supportLists]--><span",
    "style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span",
    "style='mso-list:Ignore'>1." + gap(6) + "</span></span><!--[endif]-->Saved as a web page<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraphCxSpLast style='text-indent:-.25in;mso-list:l0 level1 lfo1'><!--[if !supportLists]--><span",
    "style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span",
    "style='mso-list:Ignore'>2." + gap(6) + "</span></span><!--[endif]-->And its second item<o:p></o:p></p>",
    "",
    "<p class=MsoListParagraph style='text-indent:-.25in;mso-list:l1 level1 lfo2'><!--[if !supportLists]--><span",
    "style='font-family:Symbol;mso-fareast-font-family:Symbol;mso-bidi-font-family:",
    "Symbol'><span style='mso-list:Ignore'>&middot;" + gap(8) + "</span></span><!--[endif]-->A bullet from the same file<o:p></o:p></p>"
  ]);

  // A heading that is a list item (numbered headings).
  F.numberedHeadings = word([
    "<h1 style='margin-left:.3in;text-indent:-.3in;mso-list:l4 level1 lfo5'><![if !supportLists]><span",
    "style='mso-fareast-font-family:\"Calibri Light\";mso-bidi-font-family:\"Calibri Light\"'><span",
    "style='mso-list:Ignore'>1" + gap(5) + "</span></span><![endif]>Introduction</h1>",
    "",
    "<p class=MsoNormal>Some text under the first heading.<o:p></o:p></p>",
    "",
    "<h1 style='margin-left:.3in;text-indent:-.3in;mso-list:l4 level1 lfo5'><![if !supportLists]><span",
    "style='mso-fareast-font-family:\"Calibri Light\";mso-bidi-font-family:\"Calibri Light\"'><span",
    "style='mso-list:Ignore'>2" + gap(5) + "</span></span><![endif]>Scope</h1>"
  ]);

  // A table with a shaded header row and a serial-number column: every
  // number cell is a one-item list whose paragraph holds nothing but Word's
  // filler.
  function serialCell(n) {
    return [
      "  <td width=48 valign=top style='width:35.75pt;border:solid windowtext 1.0pt;",
      "  border-top:none;mso-border-top-alt:solid windowtext .5pt;mso-border-alt:solid windowtext .5pt;",
      "  padding:0in 5.4pt 0in 5.4pt'>",
      "  <p class=MsoListParagraph align=center style='margin-left:.25in;mso-add-space:auto;",
      "  text-align:center;text-indent:-.25in;mso-list:l2 level1 lfo3'><![if !supportLists]><span",
      "  style='mso-bidi-font-family:Calibri;mso-bidi-theme-font:minor-latin'><span",
      "  style='mso-list:Ignore'>" + n + "." + gap(6) + "</span></span><![endif]><o:p>&nbsp;</o:p></p>",
      "  </td>"
    ].join("\n");
  }
  function textCell(width, text) {
    return [
      "  <td width=" + width + " valign=top style='width:" + (width * 0.75) + "pt;border-top:none;border-left:",
      "  none;border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;",
      "  mso-border-top-alt:solid windowtext .5pt;mso-border-left-alt:solid windowtext .5pt;",
      "  mso-border-alt:solid windowtext .5pt;padding:0in 5.4pt 0in 5.4pt'>",
      "  <p class=MsoNormal>" + text + "<o:p></o:p></p>",
      "  </td>"
    ].join("\n");
  }
  F.tableWithSerialNumbers = word([
    "<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0",
    " style='border-collapse:collapse;border:none;mso-border-alt:solid windowtext .5pt;",
    " mso-yfti-tbllook:1184;mso-padding-alt:0in 5.4pt 0in 5.4pt'>",
    " <tr style='mso-yfti-irow:0;mso-yfti-firstrow:yes'>",
    "  <td width=48 valign=top style='width:35.75pt;border:solid windowtext 1.0pt;",
    "  mso-border-alt:solid windowtext .5pt;background:#D9E2F3;mso-background-themecolor:",
    "  accent1;mso-background-themetint:51;padding:0in 5.4pt 0in 5.4pt'>",
    "  <p class=MsoNormal align=center style='text-align:center'><b>No.<o:p></o:p></b></p>",
    "  </td>",
    "  <td width=240 valign=top style='width:180.0pt;border:solid windowtext 1.0pt;",
    "  border-left:none;mso-border-left-alt:solid windowtext .5pt;mso-border-alt:",
    "  solid windowtext .5pt;background:#D9E2F3;mso-background-themecolor:accent1;",
    "  mso-background-themetint:51;padding:0in 5.4pt 0in 5.4pt'>",
    "  <p class=MsoNormal><b>Item<o:p></o:p></b></p>",
    "  </td>",
    "  <td width=96 valign=top style='width:72.0pt;border:solid windowtext 1.0pt;",
    "  border-left:none;mso-border-left-alt:solid windowtext .5pt;mso-border-alt:",
    "  solid windowtext .5pt;background:#D9E2F3;mso-background-themecolor:accent1;",
    "  mso-background-themetint:51;padding:0in 5.4pt 0in 5.4pt'>",
    "  <p class=MsoNormal align=right style='text-align:right'><b>Amount<o:p></o:p></b></p>",
    "  </td>",
    " </tr>",
    " <tr style='mso-yfti-irow:1'>",
    serialCell(1),
    textCell(240, "Paper, A4"),
    textCell(96, "12.50"),
    " </tr>",
    " <tr style='mso-yfti-irow:2'>",
    serialCell(2),
    textCell(240, "Toner, <span style='color:red'>urgent</span>"),
    textCell(96, "80.00"),
    " </tr>",
    " <tr style='mso-yfti-irow:3;mso-yfti-lastrow:yes'>",
    serialCell(3),
    textCell(240, "Folders"),
    "  <td width=96 valign=top style='width:72.0pt;border-top:none;border-left:none;",
    "  border-bottom:solid windowtext 1.0pt;border-right:solid windowtext 1.0pt;",
    "  mso-border-alt:solid windowtext .5pt;background:yellow;mso-shading:windowtext;",
    "  mso-pattern:solid yellow;padding:0in 5.4pt 0in 5.4pt'>",
    "  <p class=MsoNormal>4.20<o:p></o:p></p>",
    "  </td>",
    " </tr>",
    "</table>",
    "",
    "<p class=MsoNormal><o:p>&nbsp;</o:p></p>"
  ]);

  // A paragraph border: Word draws one line on a wrapping div and tells each
  // paragraph inside "border:none", keeping the real border for itself in
  // mso-border-bottom-alt.
  F.paragraphBorder = word([
    "<p class=MsoNormal>Above the line.<o:p></o:p></p>",
    "",
    "<div style='mso-element:para-border-div;border:none;border-bottom:solid windowtext 1.0pt;",
    "mso-border-bottom-alt:solid windowtext .75pt;padding:0in 0in 1.0pt 0in'>",
    "",
    "<p class=MsoNormal style='border:none;mso-border-bottom-alt:solid windowtext .75pt;",
    "padding:0in;mso-padding-alt:0in 0in 1.0pt 0in'>First paragraph inside the border.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal style='border:none;mso-border-bottom-alt:solid windowtext .75pt;",
    "padding:0in;mso-padding-alt:0in 0in 1.0pt 0in'>Second paragraph inside the border.<o:p></o:p></p>",
    "",
    "</div>",
    "",
    "<p class=MsoNormal>Below the line.<o:p></o:p></p>"
  ]);

  // Character and paragraph formatting, Word's empty paragraphs, a web link
  // and a picture.
  F.formatting = word([
    "<p class=MsoTitle align=center style='text-align:center'><span style='font-size:20.0pt;",
    "font-family:\"Cambria\",serif;color:#1F3864;mso-themecolor:accent1;mso-themeshade:128'>Quarterly",
    "report<o:p></o:p></span></p>",
    "",
    "<p class=MsoNormal><o:p>&nbsp;</o:p></p>",
    "",
    "<p class=MsoNormal><b>Bold</b>, <i>italic</i>, <u>underlined</u>, <s>struck</s>,",
    "x<sup>2</sup> and H<sub>2</sub>O. <span style='color:red'>Red text</span> and <span",
    "style='background:yellow;mso-highlight:yellow'>highlighted text</span> and <span",
    "style='font-size:14.0pt;line-height:107%;font-family:\"Times New Roman\",serif;",
    "mso-fareast-font-family:Calibri'>a serif run</span>.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal align=right style='text-align:right'><font color=\"#00B050\" face=\"Arial\" size=4>An",
    "old font tag</font><o:p></o:p></p>",
    "",
    "<p class=MsoNormal style='text-align:justify;tab-stops:1.0in;text-autospace:none'>See <a",
    "href=\"https://example.com/report?year=2026&amp;q=3\">the full report</a> for details.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal><o:p>&nbsp;</o:p></p>",
    "",
    "<p class=MsoNormal><o:p>&nbsp;</o:p></p>",
    "",
    "<p class=MsoNormal><span style='mso-no-proof:yes'><!--[if gte vml 1]><v:shape id=\"Picture_x0020_1\"",
    " o:spid=\"_x0000_i1025\" type=\"#_x0000_t75\" style='width:120pt;height:60pt;visibility:visible'>",
    " <v:imagedata src=\"file:///C:/Temp/msohtmlclip1/01/clip_image001.png\" o:title=\"\"/>",
    "</v:shape><![endif]--><![if !vml]><img width=160 height=80",
    "src=\"https://example.com/chart.png\" alt=\"Chart of the quarter\" v:shapes=\"Picture_x0020_1\"><![endif]></span><o:p></o:p></p>",
    "",
    "<p class=MsoNormal>The end.<o:p></o:p></p>"
  ]);

  // Links of every kind Word and a web page can hand over.
  F.links = word([
    "<p class=MsoNormal>Web: <a href=\"https://example.com/a\">secure</a> and <a",
    "href=\"HTTP://example.com/b\">plain</a>.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal>Mail: <a href=\"mailto:someone@example.com\">someone@example.com</a>.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal>Script: <a href=\"javascript:alert(1)\">click <b>me</b></a>, <a",
    "href=\" JaVa&#9;Script:alert(2)\">and me</a>, <a href=\"&#1;javascript:alert(3)\">and me</a>.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal>Data: <a href=\"data:text/html,&lt;script&gt;alert(4)&lt;/script&gt;\">a page</a>.",
    "File: <a href=\"file:///C:/Temp/notes.docx\">notes</a>.<o:p></o:p></p>",
    "",
    "<p class=MsoNormal><a name=\"_Toc123456\"></a><a name=\"_Hlk98765\">A bookmarked heading</a>,",
    "a table of contents entry <a href=\"#_Toc123456\">Chapter 1</a> and a relative link <a",
    "href=\"other/page.html\">elsewhere</a>.<o:p></o:p></p>"
  ]);

  // Not from Word: what Google Docs puts on the clipboard.
  F.googleDocs = [
    "<meta charset='utf-8'><meta charset=\"utf-8\"><b style=\"font-weight:normal;\" id=\"docs-internal-guid-1a2b3c4d-7fff-0000-0000-000000000000\">",
    "<h2 dir=\"ltr\" style=\"line-height:1.38;margin-top:18pt;margin-bottom:6pt;\"><span style=\"font-size:16pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\">Meeting notes</span></h2>",
    "<p dir=\"ltr\" style=\"line-height:1.38;margin-top:0pt;margin-bottom:0pt;\"><span style=\"font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:700;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\">Decisions</span><span style=\"font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\"> taken on Monday, see </span><a href=\"https://example.com/minutes\" style=\"text-decoration:none;\"><span style=\"font-size:11pt;font-family:Arial,sans-serif;color:#1155cc;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:underline;-webkit-text-decoration-skip:none;text-decoration-skip-ink:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\">the minutes</span></a></p>",
    "<ul style=\"margin-top:0;margin-bottom:0;padding-inline-start:48px;\"><li dir=\"ltr\" style=\"list-style-type:disc;font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;\" aria-level=\"1\"><p dir=\"ltr\" style=\"line-height:1.38;margin-top:0pt;margin-bottom:0pt;\" role=\"presentation\"><span style=\"font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\">Ship on Friday</span></p></li>",
    "<li dir=\"ltr\" style=\"list-style-type:disc;font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;\" aria-level=\"1\"><p dir=\"ltr\" style=\"line-height:1.38;margin-top:0pt;margin-bottom:0pt;\" role=\"presentation\"><span style=\"font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:#ffff00;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;\">Tell the client</span></p></li></ul>",
    "</b>"
  ].join("");

  // Not from Word: a piece of a web page, with things that must not survive.
  F.webPage = [
    "<div class=\"card\" id=\"promo\" onclick=\"track()\" data-id=\"7\">",
    "<h3 class=\"title\" style=\"color: #333; position: fixed; top: 0\">Offer</h3>",
    "<script>alert('from a script tag')</script>",
    "<style>.card { display: none }</style>",
    "<p>Text with <strong>strong</strong> and <em>emphasis</em> and <code>code</code>.</p>",
    "<img src=\"https://example.com/pic.jpg\" alt=\"A picture\" onerror=\"alert('img')\" width=\"40\" loading=\"lazy\">",
    "<iframe src=\"https://example.com/frame\"></iframe>",
    "<svg width=\"10\" height=\"10\"><circle cx=\"5\" cy=\"5\" r=\"4\" onload=\"alert('svg')\"/></svg>",
    "<form action=\"/post\"><input name=\"q\" value=\"typed\"><button>Send</button></form>",
    "<a href=\"https://example.com/more\" target=\"_blank\" rel=\"noopener\" onmouseover=\"alert('a')\">More</a>",
    "<p style=\"background: url(https://example.com/bg.png) no-repeat; color: green\">Styled</p>",
    "</div>"
  ].join("\n");

  window.WPE_FIXTURES = F;
})();
