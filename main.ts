// Run with Node.js, ExcelJS, PDFKit, JSZip and tsx. Microsoft Excel is not needed.
// node --import tsx excel-to-pdf-fonts.ts Mappe2.xlsx
// --font "Arial" overrides every family in the PDF, leaving the XLSX untouched.
// Put TTF/OTF files in ./fonts or the chosen folder. Windows font folders are also checked.
// Matching ignores spaces, underscores, hyphens and case. Explicit --font requires all used faces.

import ExcelJS from "exceljs";
import JSZip from "jszip";
import PDFDocument from "pdfkit";
import { mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { buffer } from "node:stream/consumers";

// type Sheet = ExcelJS.Worksheet;
type Border = Partial<ExcelJS.Border>;
type Box = {
  cell: ExcelJS.Cell;
  top: number;
  left: number;
  bottom: number;
  right: number;
};
type Edge = {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  width: number;
  color: string;
};
const margin = 25;

type ExcelColor = Partial<ExcelJS.Color> & { indexed?: number; tint?: number };
type ResolveColor = (c?: ExcelColor) => string | undefined;

// Apply Excel's tint to HSL lightness, preserving hue and saturation.
function applyTint(hex: string, tint: number): string {
  if (!tint) return hex;
  const channels = [0, 2, 4].map(
    (i) => parseInt(hex.slice(i, i + 2), 16) / 255,
  );
  const light = (Math.min(...channels) + Math.max(...channels)) / 2;
  const t = Math.max(-1, Math.min(1, tint));
  const next = t < 0 ? light * (1 + t) : light + (1 - light) * t;
  const range = Math.min(light, 1 - light);
  const factor = range ? Math.min(next, 1 - next) / range : 0;
  return channels
    .map((c) => {
      const value = next + (c - light) * factor;
      return Math.round(255 * Math.max(0, Math.min(1, value)))
        .toString(16)
        .padStart(2, "0");
    })
    .join("");
}

function makeColorResolver(themeXml: string, stylesXml: string): ResolveColor {
  // Excel theme indices put light before dark, regardless of XML element order.
  const names = [
    "lt1",
    "dk1",
    "lt2",
    "dk2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
  ];
  const theme = [
    "FFFFFF",
    "000000",
    "EEECE1",
    "1F497D",
    "4F81BD",
    "C0504D",
    "9BBB59",
    "8064A2",
    "4BACC6",
    "F79646",
    "0000FF",
    "800080",
  ];
  const xml = themeXml.replace(/<(\/?)[\w.-]+:/g, "<$1");
  const scheme =
    xml.match(/<clrScheme\b[^>]*>([\s\S]*?)<\/clrScheme>/)?.[1] ?? "";
  for (const [i, name] of names.entries()) {
    const contents = scheme.match(
      new RegExp("<" + name + "\\b[^>]*>([\\s\\S]*?)</" + name + ">"),
    )?.[1];
    const rgb =
      contents?.match(/<srgbClr\b[^>]*\bval=["']([\da-f]{6})["']/i)?.[1] ??
      contents?.match(/<sysClr\b[^>]*\blastClr=["']([\da-f]{6})["']/i)?.[1];
    if (rgb) theme[i] = rgb;
  }

  const indexed = [
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF",
    "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF",
    "800000 008000 000080 808000 800080 008080 C0C0C0 808080",
    "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF",
    "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF",
    "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99",
    "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696",
    "003366 339966 003300 333300 993300 993366 333399 333333",
    "000000 FFFFFF",
  ]
    .join(" ")
    .split(" ");
  const custom =
    stylesXml.match(/<indexedColors\b[^>]*>([\s\S]*?)<\/indexedColors>/)?.[1] ??
    "";
  let index = 0;
  for (const m of custom.matchAll(
    /<rgbColor\b[^>]*\brgb=["']([\da-f]{6,8})["']/gi,
  )) {
    indexed[index++] = m[1]!.slice(-6);
  }

  return (c) => {
    if (!c) return undefined;
    const hex =
      c.argb?.slice(-6) ??
      (c.theme !== undefined
        ? theme[c.theme]
        : c.indexed !== undefined
          ? indexed[c.indexed]
          : undefined);
    return hex && /^[0-9a-f]{6}$/i.test(hex)
      ? "#" + applyTint(hex, c.tint ?? 0)
      : undefined;
  };
}

function thickness(b?: Partial<ExcelJS.Border>): number {
  if (!b?.style) return 0;
  if (b.style === "hair") return 0.25;
  if (b.style === "thick") return 2;
  if (b.style.startsWith("medium") || b.style === "double") return 1.25;
  return 0.5;
}

// One box per cell or merge. Keep styled blanks, including border-only cells.
function readBoxes(sheet: ExcelJS.Worksheet): Box[] {
  const boxes: Box[] = [];
  const rows = sheet.rowCount;
  for (let top = 1; top <= rows; top++) {
    const row = sheet.findRow(top);
    if (!row) continue;
    for (let left = 1; left <= row.cellCount; left++) {
      const cell = row.findCell(left);
      if (!cell || cell.master !== cell) continue;
      let bottom = top,
        right = left;
      if (cell.isMerged) {
        while (
          right < row.cellCount &&
          sheet.findCell(top, right + 1)?.master === cell
        )
          right++;
        while (
          bottom < rows &&
          sheet.findCell(bottom + 1, left)?.master === cell
        )
          bottom++;
      } else if (
        cell.value == null &&
        !cell.border &&
        !(cell.fill?.type === "pattern" && cell.fill.pattern === "solid")
      ) {
        continue;
      }
      boxes.push({ cell, top, left, bottom, right });
    }
  }
  return boxes;
}

const setFont = (doc: PDFKit.PDFDocument, font?: Partial<ExcelJS.Font>) => {
  const fontMapping: { [key: string]: { default: string; bold: string } } = {
    "Comic Sans MS": { default: "comic.ttf", bold: "comicbd.ttf" },
    Arial: { default: "arial.ttf", bold: "arialbd.ttf" },
    // TODO: use pdfkit font as default
    default: { default: "arial.ttf", bold: "arialbd.ttf" },
  };
  const fontName = font?.name || "default";
  doc.font(
    join(
      "C:\\Projekte\\util\\convert-excel-to-pdf\\fonts",
      fontName,
      font?.bold ? fontMapping[fontName].bold : fontMapping[fontName].default,
    ),
  );
};

type TextStyle = { font: Partial<ExcelJS.Font>; ink: string };
type Piece = TextStyle & { text: string; width: number; height: number };

function drawRichText(
  doc: PDFKit.PDFDocument,
  cell: ExcelJS.Cell,
  runs: ExcelJS.RichText[],
  x: number,
  y: number,
  width: number,
  height: number,
  align: "left" | "center" | "right",
  color: ResolveColor,
) {
  const base = cell.font ?? {};
  const baseInk = color(base.color) ?? "#000000";
  const wrap = cell.alignment?.wrapText === true;
  const emptyHeight = doc.currentLineHeight(true);
  const lines: { pieces: Piece[]; width: number; height: number }[] = [];
  let pieces: Piece[] = [],
    used = 0,
    tallest = 0;

  function finishLine() {
    lines.push({ pieces, width: used, height: tallest || emptyHeight });
    pieces = [];
    used = tallest = 0;
  }

  function measure(style: TextStyle, text: string): Piece {
    setFont(doc, style.font);
    return {
      font: style.font,
      ink: style.ink,
      text,
      width: doc.widthOfString(text),
      height: doc.currentLineHeight(true),
    };
  }

  function append(piece: Piece) {
    pieces.push(piece);
    used += piece.width;
    tallest = Math.max(tallest, piece.height);
  }

  // Group words across run boundaries so a color change never forces a line break.
  let word: Piece[] = [];
  let spaces: Piece[] = [];
  function flushWord() {
    if (!word.length) return;
    const required = [...spaces, ...word].reduce((n, p) => n + p.width, 0);
    if (wrap && used > 0 && used + required > width) {
      finishLine();
      spaces = [];
    }
    for (const gap of spaces) append(gap);
    for (const piece of word) {
      if (!wrap || used + piece.width <= width) {
        append(piece);
        continue;
      }
      // An unbroken word can be wider than the cell.
      for (const ch of piece.text) {
        const part = measure(piece, ch);
        if (used && used + part.width > width) finishLine();
        append(part);
      }
    }
    spaces = [];
    word = [];
  }

  for (const run of runs) {
    const style = {
      font: { ...base, ...run.font },
      ink: color(run.font?.color) ?? baseInk,
    };
    for (const token of run.text.match(/\r\n|[\r\n]|[ \t]+|[^ \t\r\n]+/g) ??
      []) {
      if (token[0] === "\n" || token[0] === "\r") {
        flushWord();
        spaces = [];
        finishLine();
      } else if (token[0] === " " || token[0] === "\t") {
        flushWord();
        spaces.push(measure(style, token.replace(/\t/g, "    ")));
      } else {
        word.push(measure(style, token));
      }
    }
  }
  flushWord();
  for (const gap of spaces) append(gap);
  finishLine();

  const total = lines.reduce((n, line) => n + line.height, 0);
  const v = cell.alignment?.vertical;
  let top =
    y +
    Math.max(
      0,
      v === "top"
        ? 1
        : v === "middle"
          ? (height - total) / 2
          : height - total - 1,
    );
  doc
    .save()
    .rect(x, y, width + 4, height)
    .clip();
  for (const line of lines) {
    if (top >= y + height) break;
    const gap = width - line.width;
    let px =
      x + 2 + (align === "right" ? gap : align === "center" ? gap / 2 : 0);
    for (const piece of line.pieces) {
      setFont(doc, piece.font);
      doc
        .fillColor(piece.ink)
        .text(piece.text, px, top + line.height - piece.height, {
          lineBreak: false,
          underline: !!piece.font.underline && piece.font.underline !== "none",
          strike: !!piece.font.strike,
        });
      px += piece.width;
    }
    top += line.height;
  }
  doc.restore();
}

function drawText(
  doc: PDFKit.PDFDocument,
  cell: ExcelJS.Cell,
  x: number,
  y: number,
  w: number,
  h: number,
  color: ResolveColor,
) {
  const text = cell.text;
  const width = w - 4;
  if (!text || width <= 0 || h <= 0) return;
  setFont(doc, cell.font);
  const a = cell.alignment;
  const numeric = cell.effectiveType === ExcelJS.ValueType.Number;
  const align =
    a?.horizontal === "center"
      ? "center"
      : a?.horizontal === "right" || (!a?.horizontal && numeric)
        ? "right"
        : "left";
  const value = cell.value;
  if (value && typeof value === "object" && "richText" in value) {
    drawRichText(doc, cell, value.richText, x, y, width, h, align, color);
    return;
  }
  const wrap = !!a?.wrapText || text.includes("\n");
  const height = wrap
    ? doc.heightOfString(text, { width })
    : doc.currentLineHeight(true);
  const dy =
    a?.vertical === "top"
      ? 1
      : a?.vertical === "middle"
        ? (h - height) / 2
        : h - height - 1;
  const ty = y + Math.max(0, dy);

  console.log(370, cell.font?.color);
  console.log(371, color(cell.font?.color));
  doc
    .save()
    .rect(x, y, w, h)
    .clip()
    .fillColor(color(cell.font?.color) ?? "#000000");
  if (wrap) {
    doc.text(text, x + 2, ty, { width, height: h + 1, align });
  } else {
    const extra = width - doc.widthOfString(text);
    const dx = align === "right" ? extra : align === "center" ? extra / 2 : 0;
    doc.text(text, x + 2 + dx, ty, { lineBreak: false });
  }
  doc.restore();
}

function drawPage(
  doc: PDFKit.PDFDocument,
  boxes: Box[],
  x: number[],
  y: number[],
  first: number,
  scale: number,
  color: ResolveColor,
  // setFont: SelectFont,
): number {
  doc.save().translate(margin, margin).scale(scale);
  const edges = new Map<string, Edge>();
  const py = (r: number) => y[r]! - y[first]!;
  let explicit = 0;

  function edge(x1: number, y1: number, x2: number, y2: number, b?: Border) {
    if (x1 === x2 && y1 === y2) return;
    const width = thickness(b);
    if (!width) return;
    const key = [x1, y1, x2, y2].join(",");
    const old = edges.get(key);
    if (old && old.width >= width) return;
    edges.set(key, {
      x1,
      y1,
      x2,
      y2,
      width,
      color: width ? (color(b?.color) ?? "#000000") : "#D0D0D0",
    });
  }

  for (const { cell, top, left, bottom, right } of boxes) {
    const x1 = x[left]!,
      x2 = x[right + 1]!,
      y1 = py(top),
      y2 = py(bottom + 1);
    if (x1 === x2 || y1 === y2) continue;
    const fill = cell.fill;
    const bg =
      fill?.type === "pattern" &&
      fill.pattern === "solid" &&
      color(fill.fgColor);
    if (bg) doc.rect(x1, y1, x2 - x1, y2 - y1).fill(bg);
    drawText(doc, cell, x1, y1, x2 - x1, y2 - y1, color);

    // Check each perimeter segment, using the master as fallback.
    const at = (
      r: number,
      c: number,
      side: "top" | "bottom" | "left" | "right",
    ) => {
      const b = cell.worksheet.findCell(r, c)?.border?.[side];
      return b?.style ? b : cell.border?.[side];
    };
    for (let c = left; c <= right; c++) {
      edge(x[c]!, y1, x[c + 1]!, y1, at(top, c, "top"));
      edge(x[c]!, y2, x[c + 1]!, y2, at(bottom, c, "bottom"));
    }
    for (let r = top; r <= bottom; r++) {
      edge(x1, py(r), x1, py(r + 1), at(r, left, "left"));
      edge(x2, py(r), x2, py(r + 1), at(r, right, "right"));
    }
  }

  // Draw each shared segment once, with thicker strokes on top at intersections.
  doc.lineCap("square");
  for (const e of [...edges.values()].sort((a, b) => a.width - b.width)) {
    if (e.width) explicit++;
    doc
      .lineWidth(e.width || 0.25)
      .strokeColor(e.color)
      .moveTo(e.x1, e.y1)
      .lineTo(e.x2, e.y2)
      .stroke();
  }
  doc.restore();
  return explicit;
}

async function worksheetToPdf(
  sheet: ExcelJS.Worksheet,
  color: ResolveColor,
): Promise<Buffer> {
  const boxes = readBoxes(sheet);
  if (!boxes.length) throw new Error("No printable cells in " + sheet.name);

  let rows = 0,
    cols = 0,
    merges = 0;
  for (const b of boxes) {
    rows = Math.max(rows, b.bottom);
    cols = Math.max(cols, b.right);
    if (b.cell.isMerged) merges++;
  }

  // One-based coordinates. Excel column widths depend on the workbook's font.
  const x = [0, 0];
  const y = [0, 0];

  for (let c = 1; c <= cols; c++) {
    const column = sheet.getColumn(c);
    const chars = column.width ?? sheet.properties.defaultColWidth ?? 8.43;
    x[c + 1] = x[c]! + (column.hidden ? 0 : (chars * 7 + 5) * 0.75);
  }

  for (let r = 1; r <= rows; r++) {
    const row = sheet.findRow(r);
    const height = row?.height ?? sheet.properties.defaultRowHeight ?? 15;
    y[r + 1] = y[r]! + (row?.hidden ? 0 : height);
  }

  if (!x[cols + 1] || !y[rows + 1])
    throw new Error("No visible rows or columns.");

  // Keep all rows connected by vertical merges on the same page.
  const blocks: { start: number; end: number; cells: Box[] }[] = [];
  let i = 0,
    tallest = 0;
  for (let start = 1; start <= rows; ) {
    const cells: Box[] = [];
    let end = start;
    while (i < boxes.length && boxes[i]!.top <= end) {
      const b = boxes[i++]!;
      end = Math.max(end, b.bottom);
      cells.push(b);
    }
    blocks.push({ start, end, cells });
    tallest = Math.max(tallest, y[end + 1]! - y[start]!);
    start = end + 1;
  }

  const doc = new PDFDocument({ size: "A4", layout: "landscape", margin: 0 });
  // const setFont = createFontSelector(doc);

  try {
    const width = doc.page.width - 2 * margin,
      height = doc.page.height - 2 * margin;
    const scale = Math.min(1, width / x[cols + 1]!, height / tallest);
    let first = 1,
      page: Box[] = [],
      count = 0,
      pages = 0;
    for (const block of blocks) {
      if ((y[block.end + 1]! - y[first]!) * scale > height + 0.001) {
        if (page.length) {
          count += drawPage(doc, page, x, y, first, scale, color);
          pages++;
          doc.addPage();
        }
        page = [];
        first = block.start;
      }
      for (const b of block.cells) page.push(b);
    }
    if (page.length) {
      count += drawPage(doc, page, x, y, first, scale, color);
      pages++;
    }
    console.log({
      sheet: sheet.name,
      merges,
      explicitBorderSegments: count,
      pages,
      scale,
    });
    if (!count) console.warn("No explicit borders drawn. Check cell styles");
    doc.end();
  } catch (error) {
    doc.destroy(error instanceof Error ? error : new Error(String(error)));
  }

  return buffer(doc);
}

// ExcelJS 4.4.0 can lose entire border records when it encounters
// <start> or <end> in styles.xml. Translate for left-to-right sheets.
// Only change the in-memory copy, and only inside the border definitions.
async function readWorkbook(
  inputPath: string,
): Promise<{ workbook: ExcelJS.Workbook; color: ResolveColor }> {
  const original = await readFile(inputPath);
  const zip = await JSZip.loadAsync(original);
  const xml = (await zip.file("xl/styles.xml")?.async("string")) ?? "";
  const theme =
    zip.file("xl/theme/theme1.xml") ??
    zip.file(/^xl\/theme\/theme\d+\.xml$/i)[0];
  const color = makeColorResolver((await theme?.async("string")) ?? "", xml);
  let bytes: Buffer = original;

  if (xml) {
    const mapped = xml.replace(
      /<borders\b[^>]*>[\s\S]*?<\/borders\s*>/g,
      (section) =>
        section.replace(
          /<(\/?)(start|end)(?=[\s/>])/g,
          (_match, slash: string, side: string) =>
            "<" + slash + (side === "start" ? "left" : "right"),
        ),
    );
    if (mapped !== xml) {
      zip.file("xl/styles.xml", mapped);
      bytes = await zip.generateAsync({ type: "nodebuffer" });
      console.log("Translated start/end border tags for ExcelJS.");
    }
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(Uint8Array.from(bytes).buffer);
  return { workbook, color };
}

async function main() {
  const inputPath = "C:\\Projekte\\util\\convert-excel-to-pdf\\Mappe2.xlsx";
  const outputPath = "C:\\Projekte\\util\\convert-excel-to-pdf\\Mappe2.pdf";

  const { workbook, color } = await readWorkbook(inputPath);
  const sheet = workbook.worksheets[0];
  const pdf = await worksheetToPdf(sheet, color);
  await writeFile(outputPath, pdf);
}

main().catch((error: unknown) => {
  console.error(error);
  process.exitCode = 1;
});
