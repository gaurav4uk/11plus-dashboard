const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType, HeadingLevel, LevelFormat, BorderStyle, Footer, PageNumber, PageBreak, VerticalAlign } = require("docx");
const W = 9638, cm = (x) => Math.round(x * 567);
const NAVY = "1F3A5F", TEAL = "2A7F8E", LIGHT = "EAF3F5", GREY = "555555", LINE = "9BB7BE", FONT = "Arial";
function runs(text, base = {}) {
  const out = []; let b = false, i = false;
  for (const part of text.split(/(<b>|<\/b>|<i>|<\/i>)/)) {
    if (part === "<b>") b = true; else if (part === "</b>") b = false; else if (part === "<i>") i = true; else if (part === "</i>") i = false;
    else if (part) out.push(new TextRun({ text: part, bold: b || base.bold, italics: i || base.italics, size: base.size, color: base.color, font: FONT }));
  }
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t, { size: o.size || 21, color: o.color, bold: o.bold, italics: o.italics }), spacing: { after: o.after ?? 100, line: o.line || 300 }, alignment: o.align, keepNext: o.keepNext });
const small = (t) => P(t, { size: 19 });
const H1 = (t, pb) => new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: !!pb, children: [new TextRun({ text: t, bold: true, size: 40, color: NAVY, font: FONT })], spacing: { before: 80, after: 160 }, keepNext: true });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, bold: true, size: 27, color: TEAL, font: FONT })], spacing: { before: 200, after: 100 }, keepNext: true });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun({ text: t, bold: true, size: 22, color: NAVY, font: FONT })], spacing: { before: 140, after: 60 }, keepNext: true });
const bullets = (items) => items.map((t) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(t, { size: 21 }), spacing: { after: 40, line: 290 } }));
const gap = (n = 120) => new Paragraph({ children: [], spacing: { after: n } });
const border = (c = LINE, s = 4) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const borders = (c, s) => ({ top: border(c, s), bottom: border(c, s), left: border(c, s), right: border(c, s) });
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const cellP = (text, o = {}) => new Paragraph({ children: runs(text, { size: o.size || 19, color: o.color, bold: o.bold }), spacing: { after: 0, line: 260 }, alignment: o.align });
function grid(rows, widths) {
  const total = widths.reduce((a, b) => a + b, 0);
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: rows.map((r, ri) => new TableRow({ tableHeader: ri === 0, cantSplit: true,
      children: r.map((c, ci) => new TableCell({ width: { size: widths[ci], type: WidthType.DXA }, borders: borders(LINE, 4),
        shading: ri === 0 ? { type: ShadingType.CLEAR, fill: NAVY, color: "auto" } : ri % 2 === 0 ? { type: ShadingType.CLEAR, fill: LIGHT, color: "auto" } : undefined,
        margins: { top: 70, bottom: 70, left: 110, right: 110 }, children: [cellP(c, { color: ri === 0 ? "FFFFFF" : undefined, bold: ri === 0 })] })) })) });
}
const box = (paras) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W],
  rows: [new TableRow({ children: [new TableCell({ width: { size: W, type: WidthType.DXA }, borders: borders(TEAL, 6), shading: { type: ShadingType.CLEAR, fill: LIGHT, color: "auto" }, margins: { top: 120, bottom: 120, left: 180, right: 180 }, children: paras })] })] });
function dayHeader(label, topic, meta) {
  const wl = cm(12.5), wr = W - cm(12.5);
  const mk = (w, children) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: { top: NONE, bottom: NONE, left: NONE, right: NONE }, shading: { type: ShadingType.CLEAR, fill: NAVY, color: "auto" }, verticalAlign: VerticalAlign.CENTER, margins: { top: 140, bottom: 140, left: 180, right: 180 }, children });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [wl, wr], rows: [new TableRow({ children: [
    mk(wl, [new Paragraph({ children: [new TextRun({ text: `${label}: ${topic}`, bold: true, size: 28, color: "FFFFFF", font: FONT })] })]),
    mk(wr, [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: meta, size: 20, color: "FFFFFF", font: FONT })] })])] })] });
}
function questions(qs) {
  const w = [cm(0.9), cm(11.6), W - cm(12.5)], bb = { top: NONE, left: NONE, right: NONE, bottom: border("CCCCCC", 4) };
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: w, rows: qs.map((t, i) => new TableRow({ cantSplit: true, children: [
    new TableCell({ width: { size: w[0], type: WidthType.DXA }, borders: bb, margins: { top: 100, bottom: 130, left: 40, right: 40 }, children: [cellP(`${i + 1}.`, { size: 22 })] }),
    new TableCell({ width: { size: w[1], type: WidthType.DXA }, borders: bb, margins: { top: 100, bottom: 130, left: 60, right: 100 }, children: [cellP(t, { size: 22 })] }),
    new TableCell({ width: { size: w[2], type: WidthType.DXA }, borders: bb, margins: { top: 100, bottom: 130, left: 60, right: 60 }, children: [cellP("Answer: ________", { size: 20, color: "888888" })] })] })) });
}
function answers(al) {
  const w = [cm(0.9), W - cm(0.9)], nb = { top: NONE, bottom: NONE, left: NONE, right: NONE };
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: w, rows: al.map((t, i) => new TableRow({ cantSplit: true, children: [
    new TableCell({ width: { size: w[0], type: WidthType.DXA }, borders: nb, margins: { top: 30, bottom: 30, left: 40, right: 40 }, children: [cellP(`${i + 1}.`, { size: 20 })] }),
    new TableCell({ width: { size: w[1], type: WidthType.DXA }, borders: nb, margins: { top: 30, bottom: 30, left: 60, right: 60 }, children: [cellP(t, { size: 20 })] })] })) });
}
const mkDoc = (title, footerText, children, out) => {
  const doc = new Document({ creator: "Claude", title, styles: { default: { document: { run: { font: FONT, size: 21 } } } },
    numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
    sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1020, bottom: 1020, left: 1134, right: 1134 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: footerText + "   |   Page ", size: 17, color: GREY, font: FONT }), new TextRun({ children: [PageNumber.CURRENT], size: 17, color: GREY, font: FONT })] })] }) },
      children }] });
  Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("built", out); });
};
// HOW TO ADD TO THE CONFIDENCE NOTES (run: node build_notes.js)
// 1. After each marked week, find the question types he lost marks on.
// 2. If the topic is new: add a row at the NEW-INDEX-ROWS marker, a note(...) call at the NEW-NOTES marker, and an al(...) line at the NEW-ANSWERS marker.
//    Number it as the next note. Use: the big idea, steps, a worked example, a trap, and two "Try it" questions.
// 3. If the topic is already covered: add a worked example to that note instead and mention it in the update log.
// 4. Add a row at the NEW-LOG-ROWS marker (When / What changed / Based on).
// 5. Run the script. It writes 11plus_Confidence_Notes.docx to /mnt/user-data/outputs and copies it into the GitHub package.
const S = [];
S.push(new Paragraph({ children: [], spacing: { before: 400 } }));
S.push(P("Confidence Notes", { size: 60, bold: true, color: NAVY, align: AlignmentType.CENTER, after: 160 }));
S.push(P("Easy guides to the question types that cost the most marks", { size: 26, color: GREY, align: AlignmentType.CENTER, after: 300 }));
S.push(box([
  P("<b>How to use these notes</b>", { after: 60 }),
  ...bullets([
    "Read one note a day (5 minutes). Do the two 'Try it' questions. Check the answers on the last page.",
    "Every note has the same shape: the idea, the steps, a worked example, the trap to avoid.",
    "Mistakes are how we find out what to practise. Your scores in the last weeks show lots of questions you <b>can</b> do. These notes help with the rest."])
]));
S.push(H2("Contents"));
S.push(grid([
  ["#", "Topic", "Why it matters", "Added"],
  ["1", "Time and duration", "Right answers, but marks lost on units and am/pm", "After Week 5"],
  ["2", "Number and letter sequences", "Growing gaps are the most common slip", "After Week 5"],
  ["3", "Perimeter, area and missing sides", "Working backwards and cut-out shapes", "After Week 5"],
  ["4", "Speech punctuation", "Quick marks in English and in verbal reasoning", "After Week 5"],
  ["5", "Counting shapes", "A fixed method gives the right total every time", "After Week 5"],
  ["6", "Mirror lines and 3D shapes", "Two rules and one table to learn", "After Week 5"],
  ["7", "Comprehension answers", "How to explain what the text suggests", "After Week 5"],
  ["8", "Multiple-choice technique", "Calm, careful and using the full time", "After Week 5"],
  ["9", "Read and answer every part of the question", "Half-answers and wrong units lose easy marks", "After Week 6"],
  // NEW-INDEX-ROWS (add new rows above this line)
], [cm(1), cm(5.6), cm(8), W - cm(14.6)]));
S.push(H2("Update log"));
S.push(grid([
  ["When", "What changed", "Based on"],
  ["After Week 5", "Notes 1 to 8 created", "Marked Weeks 1 to 5"],
  ["After Week 6", "Note 9 added. Extra worked examples in Notes 1, 2, 5 and 6", "Marked Week 6"],
  // NEW-LOG-ROWS (add new rows above this line)
], [cm(3), cm(8.5), W - cm(11.5)]));

const note = (n, title, idea, steps, example, trap, tryit) => {
  S.push(new Paragraph({ children: [new PageBreak()] }));
  S.push(H1(`${n}. ${title}`));
  S.push(box([P(`<b>The big idea:</b> ${idea}`, { after: 0 })]));
  S.push(H3("Steps"));
  S.push(...bullets(steps));
  S.push(H3("Worked example"));
  example.forEach((e) => S.push(P(e, { after: 50 })));
  S.push(H3("Watch out"));
  S.push(...bullets(trap));
  S.push(H3("Try it"));
  tryit.forEach((t, i) => S.push(P(`${i + 1}. ${t}`, { after: 60 })));
};

note(1, "Time and duration",
  "Don't subtract clock times like ordinary numbers. Jump to the next hour, then whole hours, then the rest.",
  ["Jump from the start time to the next whole hour.", "Jump whole hours until you are on the last hour.", "Jump the remaining minutes.", "Add the jumps and write the units: <b>h</b> and <b>min</b>.", "Check am or pm."],
  ["<b>11:45 to 14:10.</b>", "11:45 to 12:00 = 15 min. 12:00 to 14:00 = 2 h. 14:00 to 14:10 = 10 min.", "Total = 2 h 25 min.", "<b>1:50 pm + 3 h 25 min.</b> Add the hours first: 4:50 pm. Then 25 minutes: 4:50 to 5:00 is 10, plus 15 more = <b>5:15 pm</b>.", "<b>New (Week 6): 8:15 am to 9:05 am.</b> Taking 815 from 905 as numbers gives 90, which is wrong. Jump instead: 8:15 to 9:00 is 45 min, then 5 more = <b>50 min</b>.", "<b>6:50 pm to 9:20 pm in minutes.</b> 6:50 to 7:00 = 10 min. 7:00 to 9:00 = 120 min. 9:00 to 9:20 = 20 min. Total 10 + 120 + 20 = <b>150 min</b>. Use each jump once."],
  ["Write the answer as <b>2 h 25 min</b>, not just 2:25, unless the question shows a clock time.", "If the question says <b>minutes</b>, change hours to minutes: 2 h 25 min = 145 min.", "24-hour times: subtract 12 for pm. 21:10 = 9:10 pm."],
  ["How long from 08:50 to 11:15?", "What time is 2 h 35 min after 3:40 pm?"]);

note(2, "Number and letter sequences",
  "Write the gaps between the numbers. The pattern in the gaps is the rule.",
  ["Write the gap between each pair of numbers.", "Look at the gaps: are they the same, growing, or doubling?", "Continue the gaps to find the next number.", "For letters, change letters to numbers first (A=1, B=2 … Z=26)."],
  ["<b>1, 2, 4, 7, 11, ?</b> Gaps: +1, +2, +3, +4. Next gap is +5, so the answer is <b>16</b>.", "<b>3, 8, 13, 18, ?</b> Every gap is +5, so <b>23</b>.", "<b>A, C, F, J, ?</b> Positions 1, 3, 6, 10. Gaps +2, +3, +4. Next +5 gives 15 = <b>O</b>.", "<b>5, 10, 20, 40, ?</b> Gaps: +5, +10, +20. When the gaps double, the numbers double (×2), so the answer is <b>80</b>.", "<b>2, 5, 9, 14, ?</b> Gaps: +3, +4, +5. The next gap is +6, so the answer is <b>20</b>. Write the gaps every time."],
  ["Test your rule on <i>every</i> pair, not just the first two.", "Other patterns: ×2 (1, 2, 4, 8), square numbers (1, 4, 9, 16), alternating (two patterns mixed together)."],
  ["2, 5, 9, 14, ?", "2, 4, 8, 16, ?"]);

note(3, "Perimeter, area and missing sides",
  "Perimeter is the distance around. Area is the space inside. Use the right unit for each.",
  ["Perimeter = add all the sides. Unit: cm.", "Area of a rectangle = length × width. Unit: sq cm.", "Missing side from the perimeter: halve the perimeter, then subtract the side you know.", "Missing side from the area: divide the area by the side you know.", "Cut-out shapes: big area minus small area.", "Scaling (recipes): find the amount for <b>one</b> first."],
  ["<b>Perimeter 30 cm, width 6 cm.</b> 30 ÷ 2 = 15. Then 15 − 6 = <b>9 cm</b>.", "<b>Area 72 sq cm, width 8 cm.</b> 72 ÷ 8 = <b>9 cm</b>.", "<b>12 × 7 with a 4 × 3 cut out.</b> 84 − 12 = <b>72 sq cm</b>.", "<b>250 g for 4 people, how much for 10?</b> 250 ÷ 4 = 62.5 g each. Then 62.5 × 10 = <b>625 g</b>."],
  ["Always write the unit, and use the right one: 625 <b>g</b>, not £6.25.", "Half the perimeter is length + width. That is the quick trick for missing sides."],
  ["A rectangle has a perimeter of 24 cm and is 8 cm long. How wide is it?", "A 10 cm by 6 cm rectangle has a 2 cm by 2 cm square cut out. What area is left?"]);

note(4, "Speech punctuation",
  "Punctuation about the speech goes inside the speech marks. Then add who said it.",
  ["Open the speech marks and use a capital letter for the first spoken word.", "End the spoken words with a comma, question mark or exclamation mark, <b>inside</b> the speech marks.", "Close the speech marks.", "Write who spoke. Use a small letter for the next word unless it is a name.", "Finish with a full stop."],
  ["<b>is this your bag asked the teacher</b> becomes", "\u201CIs this your bag?\u201D asked the teacher.", "<b>run shouted mum</b> becomes \u201CRun!\u201D shouted Mum.", "<b>i can swim said ben</b> becomes \u201CI can swim,\u201D said Ben."],
  ["Never use a full stop before 'said' or 'asked'.", "A question mark or exclamation mark <b>replaces</b> the comma.", "Names have capital letters: Mum, Dad, Ben, Mr Hale."],
  ["we won cheered the crowd", "where are my shoes asked dad"]);

note(5, "Counting shapes",
  "Count in a fixed order: smallest first, then the next size up. Never jump around.",
  ["Count the smallest shapes.", "Count shapes made of 2 small ones, then 3, then 4 and so on.", "Add the totals."],
  ["<b>Squares in a 4 × 4 grid.</b> Size 1: 16. Size 2: 9. Size 3: 4. Size 4: 1. Total <b>30</b>.", "<b>3 × 3 grid:</b> 9 + 4 + 1 = <b>14</b>. <b>2 × 2 grid:</b> 4 + 1 = <b>5</b>.", "<b>Square with both diagonals.</b> 4 small triangles + 4 bigger ones made of 2 small = <b>8</b>.", "<b>Triangle split into 4 by joining midpoints.</b> 4 small + 1 big = <b>5</b>.", "<b>Why 4 × 4 is 30, not 39:</b> count each size once. Size 1: 16. Size 2: 9. Size 3: 4. Size 4: 1. 16 + 9 + 4 + 1 = 30.", "<b>Triangle split into 4 by the midpoints:</b> 4 small triangles, plus the 1 big triangle that is all of them together, is 5. Tick each shape as you count."],
  ["Number each small shape with a pencil as you count.", "Do not forget the single biggest shape.", "Pattern for squares: add the square numbers, 1 + 4 + 9 + 16 …"],
  ["How many squares of any size are in a 5 × 5 grid?", "How many squares of any size are in a 2 × 2 grid?"]);

note(6, "Mirror lines and 3D shapes",
  "A vertical mirror flips left and right. A horizontal mirror flips up and down. Learn the shape facts.",
  ["Find out which way the mirror line runs.", "Vertical mirror line (|): left and right swap, up and down stay.", "Horizontal mirror line (\u2014): up and down swap, left and right stay.", "An arrow that points <i>along</i> the mirror line does not change."],
  ["<b>Arrow points left, horizontal mirror.</b> Only up and down swap, so it still points <b>left</b>.", "<b>Arrow points up, vertical mirror.</b> Only left and right swap, so it still points <b>up</b>.", "<b>Easy picture:</b> a vertical mirror is like a mirror on the wall: left and right swap. A horizontal mirror is like a lake: the reflection is upside down.", "<b>Arrow points down, vertical mirror (wall).</b> Only left and right swap, so it still points <b>down</b>.", "<b>Arrow points right, horizontal mirror (lake).</b> Only up and down swap, so it still points <b>right</b>."],
  ["Don't mix up faces (flat sides), edges (lines) and corners (points)."],
  ["Arrow points right, vertical mirror. Which way does it point?", "How many faces does a cuboid have?"]);
S.push(grid([
  ["Shape", "Faces", "Edges", "Corners"],
  ["Cube or cuboid", "6", "12", "8"],
  ["Square-based pyramid", "5", "8", "5"],
  ["Triangular prism", "5", "9", "6"],
  ["Sphere", "0 flat", "0", "0"],
], [cm(6), cm(3.5), cm(3.5), W - cm(13)]));
S.push(gap(60));
S.push(small("Memory trick: cuboid faces are 6 (like a die). Eight is the number of corners, not faces. Edges: 4 along the top + 4 along the bottom + 4 going up = 12."));

note(7, "Comprehension answers",
  "Say what the text suggests, then prove it with a short quote. Use Point, Evidence, Explain.",
  ["<b>Point:</b> answer the question in one clear sentence.", "<b>Evidence:</b> add a short quote or detail from the passage.", "<b>Explain:</b> say what the evidence tells you.", "For 'what does the word mean' questions, swap in a simple word that fits."],
  ["<b>Why did Mr Hale stare at the boat?</b>", "Point: He felt sad or thoughtful. Evidence: the boat 'sat low and still'. Explain: it looked like it would never sail again.", "<b>Word meanings:</b> trudged = walked slowly and heavily. Wheeling = circling. Murmured = said quietly."],
  ["'He looked at his hard work' is a guess with no evidence. Add a quote.", "Answer in full sentences. Copy words exactly when asked to 'find and copy'."],
  ["Why do you think Gran did not look up at the clock?", "What does 'crept' tell you about the way Nina moved?"]);

note(8, "Multiple-choice technique",
  "Accuracy beats speed. Read every option, remove wrong ones, and use your time to double-check.",
  ["Read the question twice. Underline what it asks.", "Work out your own answer first, then look for it.", "Read all the options before choosing.", "Cross out options that are clearly wrong.", "Fill in the answer sheet carefully, in the right row.", "If you finish early, redo two hard questions from scratch."],
  ["If a quiz of 20 minutes takes you 6 minutes, you have 14 minutes to check. Use them: that is a free chance to win back marks."],
  ["Don't leave answers blank. Guess if you must, after crossing out.", "Check you are on the right row of the answer sheet every few questions."],
  ["How many minutes should you spend on each of 12 questions in a 20-minute quiz?", "What is the first step after reading a question?"]);

note(9, "Read and answer every part of the question",
  "Many marks are lost by a good answer that is only half of what was asked. Underline each part before you answer.",
  ["Read the question and underline every part: 'and', 'both', 'give evidence', 'give units'.", "Count the parts and number them 1, 2.", "Answer each part in the form asked: units (g, not kg), minutes (not h:mm), am or pm.", "Copy numbers and sentences exactly as they are written in the question.", "Read the question once more and tick each part you have answered."],
  ["<b>Write the plural of key and the plural of leaf.</b> Two parts: keys and leaves. Writing only 'leaves' earns half the marks.", "<b>4.5 kg \u2212 1.75 kg = ? g.</b> The question asks for grams, so the answer is 2,750 g, not 2.75 kg.", "<b>Why did Nina not call for Dad? Give evidence.</b> Two parts: the reason, and a short quote from the passage."],
  ["When copying a sentence to punctuate, keep it exactly: 'can you hear that' must not become 'can I hear that'.", "A correct choice must be written correctly too: simile, not simily."],
  ["Write the plural of baby and the plural of wolf.", "2.25 litres + 0.5 litres = ? ml"]);
// NEW-NOTES (add new note(...) calls above this line)
S.push(H1("Check yourself: answers", true));
const al = (t, a) => { S.push(H3(t)); S.push(P(a, { size: 20 })); };
al("1. Time", "(1) 2 h 25 min. (2) 6:15 pm.");
al("2. Sequences", "(1) 20 (gaps +3, +4, +5, +6). (2) 32 (doubling).");
al("3. Perimeter and area", "(1) 4 cm (24 ÷ 2 = 12; 12 − 8). (2) 56 sq cm (60 − 4).");
al("4. Speech punctuation", "(1) \u201CWe won!\u201D cheered the crowd. (2) \u201CWhere are my shoes?\u201D asked Dad.");
al("5. Counting shapes", "(1) 55 (25 + 16 + 9 + 4 + 1). (2) 5.");
al("6. Mirrors and shapes", "(1) left. (2) 6.");
al("7. Comprehension", "(1) Gran was not surprised because she expected it, shown by 'so he's finally home'. (2) That Nina moved slowly and quietly, trying not to be heard.");
al("8. Multiple choice", "(1) About 1 minute and 40 seconds on each, leaving a few minutes to check. (2) Work out your own answer before looking at the options.");
al("9. Read every part", "(1) babies; wolves. (2) 2,750 ml (2.25 l + 0.5 l = 2.75 l).");
// NEW-ANSWERS (add new al(...) lines above this line)
S.push(gap(120));
S.push(box([P("<b>You have already got many of these right.</b> Reading these notes once or twice is the quickest way to turn near-misses into marks.", { after: 0 })]));
mkDoc("11+ Confidence Notes", "11+ Confidence Notes", S, "/mnt/user-data/outputs/11plus_Confidence_Notes.docx");

process.on("exit", () => { try { fs.copyFileSync("/mnt/user-data/outputs/11plus_Confidence_Notes.docx", "/mnt/user-data/outputs/11plus-dashboard/assets/booklets/11plus_Confidence_Notes.docx"); } catch (e) {} });
