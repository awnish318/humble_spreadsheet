export type PrintPageSetup = {
  orientation: "portrait" | "landscape";
  paper: "A4" | "Letter";
  margins: "narrow" | "normal" | "wide";
  header: string;
  footer: string;
  printGridlines: boolean;
  printHeadings: boolean;
  repeatHeaderRow: boolean;
  printArea: string;
  scale: number;
};

export type PrintPdfStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  align?: "left" | "center" | "right";
  color?: string;
  bg?: string;
  numFmt?: string;
  decimals?: number;
  wrap?: boolean;
  border?: boolean;
  fontFamily?: string;
  fontSize?: number;
};

export type PrintPdfMerge = { r1: number; c1: number; r2: number; c2: number };

export type PrintPdfInput = {
  rowIndices: number[];
  colIndices: number[];
  values: Record<string, string>;
  styles?: Record<string, PrintPdfStyle>;
  merges?: PrintPdfMerge[];
  pageSetup: PrintPageSetup;
};

type Rgb = [number, number, number];

const PAGE_SIZES: Record<string, [number, number]> = {
  A4: [595.28, 841.89],
  Letter: [612, 792],
};

const MARGIN_POINTS: Record<string, number> = {
  narrow: 24,
  normal: 48,
  wide: 72,
};

const WIN_ANSI_EXTRA: Record<number, number> = {
  0x20ac: 0x80,
  0x201a: 0x82,
  0x0192: 0x83,
  0x201e: 0x84,
  0x2026: 0x85,
  0x2020: 0x86,
  0x2021: 0x87,
  0x02c6: 0x88,
  0x2030: 0x89,
  0x0160: 0x8a,
  0x2039: 0x8b,
  0x0152: 0x8c,
  0x017d: 0x8e,
  0x2018: 0x91,
  0x2019: 0x92,
  0x201c: 0x93,
  0x201d: 0x94,
  0x2022: 0x95,
  0x2013: 0x96,
  0x2014: 0x97,
  0x02dc: 0x98,
  0x2122: 0x99,
  0x0161: 0x9a,
  0x203a: 0x9b,
  0x0153: 0x9c,
  0x017e: 0x9e,
  0x0178: 0x9f,
};

function clamp(value: number, min: number, max: number): number {
  if (!Number.isFinite(value)) return min;
  return Math.max(min, Math.min(max, value));
}

function columnLetter(index: number): string {
  let n = Math.max(0, Math.trunc(index)) + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function pdfNumber(value: number): string {
  if (!Number.isFinite(value)) return "0";
  const rounded = Math.round(value * 100) / 100;
  if (rounded === 0) return "0";
  return String(rounded);
}

function pdfTextString(text: string): string {
  let out = "";
  for (const ch of String(text)) {
    const cp = ch.codePointAt(0) ?? 32;
    let byte = 63;
    if (cp === 9 || cp === 10 || cp === 13) byte = 32;
    else if (cp >= 32 && cp <= 126) byte = cp;
    else if (cp >= 160 && cp <= 255) byte = cp;
    else if (WIN_ANSI_EXTRA[cp] !== undefined) byte = WIN_ANSI_EXTRA[cp];
    if (byte === 0x28 || byte === 0x29 || byte === 0x5c) {
      out += `\\${String.fromCharCode(byte)}`;
    } else if (byte >= 32 && byte <= 126) {
      out += String.fromCharCode(byte);
    } else {
      out += `\\${byte.toString(8).padStart(3, "0")}`;
    }
  }
  return `(${out})`;
}

function parseHexColor(color: string | undefined): Rgb | null {
  if (typeof color !== "string") return null;
  const match = color.trim().match(/^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/);
  if (!match) return null;
  const hex = match[1].length === 3
    ? match[1].split("").map((ch) => ch + ch).join("")
    : match[1];
  const value = Number.parseInt(hex, 16);
  if (!Number.isFinite(value)) return null;
  return [
    ((value >> 16) & 255) / 255,
    ((value >> 8) & 255) / 255,
    (value & 255) / 255,
  ];
}

/** Approximate Helvetica text width in PDF points. */
function measureText(text: string, fontSize: number): number {
  let units = 0;
  for (const ch of String(text)) {
    const cp = ch.codePointAt(0) ?? 32;
    if (cp === 32) units += 0.28;
    else if (cp >= 48 && cp <= 57) units += 0.556;
    else if (cp >= 65 && cp <= 90) units += 0.67;
    else if (cp >= 97 && cp <= 122) units += 0.52;
    else if (cp === 46 || cp === 44 || cp === 58 || cp === 59) units += 0.28;
    else units += 0.56;
  }
  return units * fontSize;
}

function wrapText(text: string, maxWidth: number, fontSize: number): string[] {
  const lines: string[] = [];
  for (const paragraph of String(text).split(/\r?\n/)) {
    if (paragraph === "") {
      lines.push("");
      continue;
    }
    let line = "";
    for (const ch of paragraph) {
      const candidate = line + ch;
      if (line !== "" && measureText(candidate, fontSize) > maxWidth) {
        lines.push(line);
        line = ch === " " ? "" : ch;
      } else {
        line = candidate;
      }
    }
    lines.push(line);
  }
  return lines.length > 0 ? lines : [""];
}

function cellFont(style: PrintPdfStyle | undefined, forceBold = false): string {
  const bold = !!style?.bold || forceBold;
  const italic = !!style?.italic;
  if (bold && italic) return "F4";
  if (bold) return "F2";
  if (italic) return "F3";
  return "F1";
}

function cellFontSize(style: PrintPdfStyle | undefined, scale: number): number {
  const raw = typeof style?.fontSize === "number" && Number.isFinite(style.fontSize) && style.fontSize > 0
    ? style.fontSize
    : 10;
  return clamp(raw * scale, 4, 72);
}

function isNumericText(text: string): boolean {
  return text !== "" && /^-?[$€£]?[\d,]+(\.\d+)?%?$/.test(text.trim());
}

function normalizeIndexList(list: unknown): number[] {
  if (!Array.isArray(list)) return [];
  const seen = new Set<number>();
  for (const value of list) {
    if (typeof value === "number" && Number.isInteger(value) && value >= 0) seen.add(value);
  }
  return [...seen].sort((a, b) => a - b);
}

function paginateRows(
  rows: number[],
  rowHeights: Map<number, number>,
  baseRowHeight: number,
  capacity: number,
): number[][] {
  if (rows.length === 0) return [[]];
  const pages: number[][] = [];
  let current: number[] = [];
  let used = 0;
  for (const row of rows) {
    const height = rowHeights.get(row) ?? baseRowHeight;
    if (current.length > 0 && used + height > capacity + 0.01) {
      pages.push(current);
      current = [];
      used = 0;
    }
    current.push(row);
    used += height;
  }
  if (current.length > 0) pages.push(current);
  return pages.length > 0 ? pages : [[]];
}

function assemblePdf(pageWidth: number, pageHeight: number, streams: string[]): string {
  const objects: Array<string | null> = [];
  objects[0] = "<< /Type /Catalog /Pages 2 0 R >>";
  objects[1] = "";
  objects[2] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
  objects[3] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>";
  objects[4] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>";
  objects[5] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-BoldOblique /Encoding /WinAnsiEncoding >>";

  let nextId = 7;
  const pageIds: number[] = [];
  for (const stream of streams) {
    const contentId = nextId++;
    const pageId = nextId++;
    pageIds.push(pageId);
    objects[contentId - 1] = `<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`;
    objects[pageId - 1] =
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pdfNumber(pageWidth)} ${pdfNumber(pageHeight)}] ` +
      `/Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> /Contents ${contentId} 0 R >>`;
  }
  objects[1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] /Count ${pageIds.length} >>`;

  let output = "%PDF-1.4\n% Sheet Desktop PDF\n";
  const offsets: number[] = [];
  for (let id = 1; id <= objects.length; id += 1) {
    offsets[id] = output.length;
    output += `${id} 0 obj\n${objects[id - 1] ?? "<< >>"}\nendobj\n`;
  }
  const xrefOffset = output.length;
  output += `xref\n0 ${objects.length + 1}\n`;
  output += "0000000000 65535 f \n";
  for (let id = 1; id <= objects.length; id += 1) {
    output += `${String(offsets[id]).padStart(10, "0")} 00000 n \n`;
  }
  output += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;
  return output;
}

export function buildWorksheetPdf(input: PrintPdfInput): string {
  const rowIndices = normalizeIndexList(input.rowIndices);
  const colIndices = normalizeIndexList(input.colIndices);
  const styles = input.styles || {};
  const merges = Array.isArray(input.merges) ? input.merges : [];
  const setup = input.pageSetup;
  const scale = clamp(Number(setup.scale) || 100, 10, 400) / 100;

  const size = PAGE_SIZES[setup.paper] || PAGE_SIZES.A4;
  const landscape = setup.orientation === "landscape";
  const pageWidth = landscape ? size[1] : size[0];
  const pageHeight = landscape ? size[0] : size[1];
  const margin = MARGIN_POINTS[setup.margins] ?? MARGIN_POINTS.normal;
  const header = typeof setup.header === "string" ? setup.header.trim() : "";
  const footer = typeof setup.footer === "string" ? setup.footer.trim() : "";
  const showHeadings = !!setup.printHeadings;
  const headingColWidth = showHeadings ? 22 : 0;
  const headingRowHeight = showHeadings ? 14 : 0;
  const contentLeft = margin;
  const contentRight = pageWidth - margin;
  const contentTop = margin + (header ? 16 : 0);
  const contentBottom = pageHeight - margin - 16;
  const availableWidth = Math.max(72, contentRight - contentLeft - headingColWidth);
  const availableHeight = Math.max(72, contentBottom - contentTop - headingRowHeight);
  const baseRowHeight = Math.max(10, 17 * scale);
  const cellPadX = Math.max(2, 3.5 * scale);
  const cellPadY = Math.max(1.5, 2.5 * scale);

  const colWidths = new Map<number, number>();
  for (const col of colIndices) {
    let width = Math.max(42, 64 * scale);
    for (const row of rowIndices) {
      const key = `${row}_${col}`;
      const style = styles[key];
      const text = input.values[key] ?? "";
      if (!text) continue;
      const fontSize = cellFontSize(style, scale);
      const cap = (style?.wrap ? 150 : 260) * scale;
      for (const line of String(text).split(/\r?\n/)) {
        width = Math.max(width, Math.min(cap, measureText(line, fontSize) + cellPadX * 2));
      }
    }
    if (showHeadings) {
      width = Math.max(width, measureText(columnLetter(col), Math.max(7, 8 * scale)) + 10);
    }
    colWidths.set(col, Math.min(width, availableWidth));
  }

  const rowHeights = new Map<number, number>();
  for (const row of rowIndices) {
    let height = baseRowHeight;
    for (const col of colIndices) {
      const key = `${row}_${col}`;
      const style = styles[key];
      const text = String(input.values[key] ?? "");
      const fontSize = cellFontSize(style, scale);
      height = Math.max(height, fontSize * 1.35 + cellPadY * 2);
      if (text && (style?.wrap || text.includes("\n"))) {
        const innerWidth = Math.max(8, (colWidths.get(col) ?? 60) - cellPadX * 2);
        const lines = wrapText(text, innerWidth, fontSize).length;
        height = Math.max(height, lines * fontSize * 1.2 + cellPadY * 2);
      }
    }
    rowHeights.set(row, Math.min(height, availableHeight));
  }

  const columnChunks: number[][] = [];
  {
    let current: number[] = [];
    let used = 0;
    for (const col of colIndices) {
      const width = colWidths.get(col) ?? 60;
      if (current.length > 0 && used + width > availableWidth + 0.01) {
        columnChunks.push(current);
        current = [];
        used = 0;
      }
      current.push(col);
      used += width;
    }
    if (current.length > 0) columnChunks.push(current);
    if (columnChunks.length === 0) columnChunks.push([]);
  }

  const repeatHeader = !!setup.repeatHeaderRow && rowIndices.length > 1;
  const headerRow = repeatHeader ? rowIndices[0] : null;
  const bodyRows = repeatHeader ? rowIndices.slice(1) : rowIndices;
  let rowPages: number[][];
  if (headerRow != null) {
    const headerHeight = rowHeights.get(headerRow) ?? baseRowHeight;
    const bodyPages = paginateRows(
      bodyRows,
      rowHeights,
      baseRowHeight,
      Math.max(baseRowHeight, availableHeight - headerHeight),
    );
    if (bodyRows.length === 0) rowPages = [[headerRow]];
    else rowPages = bodyPages.map((page) => [headerRow, ...page]);
  } else {
    rowPages = paginateRows(rowIndices, rowHeights, baseRowHeight, availableHeight);
  }

  const totalPages = Math.max(1, columnChunks.length * rowPages.length);
  const streams: string[] = [];
  let pageNumber = 1;

  for (const cols of columnChunks) {
    for (const renderRows of rowPages) {
      const ops: string[] = [];
      const rectOp = (x: number, top: number, width: number, height: number) =>
        `${pdfNumber(x)} ${pdfNumber(pageHeight - top - height)} ${pdfNumber(width)} ${pdfNumber(height)} re`;
      const drawText = (
        text: string,
        x: number,
        baselineTop: number,
        font: string,
        fontSize: number,
        color: Rgb,
      ) => {
        ops.push(
          `BT /${font} ${pdfNumber(fontSize)} Tf ${pdfNumber(color[0])} ${pdfNumber(color[1])} ${pdfNumber(color[2])} rg ` +
          `1 0 0 1 ${pdfNumber(x)} ${pdfNumber(pageHeight - baselineTop)} Tm ${pdfTextString(text)} Tj ET`,
        );
      };
      const fillRect = (x: number, top: number, width: number, height: number, color: Rgb) => {
        ops.push(`${pdfNumber(color[0])} ${pdfNumber(color[1])} ${pdfNumber(color[2])} rg ${rectOp(x, top, width, height)} f`);
      };
      const strokeRect = (
        x: number,
        top: number,
        width: number,
        height: number,
        color: Rgb,
        lineWidth: number,
      ) => {
        ops.push(
          `${pdfNumber(color[0])} ${pdfNumber(color[1])} ${pdfNumber(color[2])} RG ${pdfNumber(lineWidth)} w ` +
          `${rectOp(x, top, width, height)} S`,
        );
      };

      if (header) {
        const headerSize = 8;
        const headerWidth = measureText(header, headerSize);
        drawText(
          header,
          Math.max(margin, (pageWidth - headerWidth) / 2),
          Math.max(10, margin - 6),
          "F1",
          headerSize,
          [0.35, 0.35, 0.35],
        );
      }
      const footerBaseline = pageHeight - Math.max(10, margin - 10);
      if (footer) {
        drawText(footer, margin, footerBaseline, "F1", 8, [0.35, 0.35, 0.35]);
      }
      const pageLabel = `Page ${pageNumber} of ${totalPages}`;
      const pageLabelWidth = measureText(pageLabel, 8);
      drawText(pageLabel, contentRight - pageLabelWidth, footerBaseline, "F1", 8, [0.35, 0.35, 0.35]);

      const tableLeft = contentLeft + headingColWidth;
      const tableTop = contentTop + headingRowHeight;

      if (showHeadings) {
        const headingFill: Rgb = [0.95, 0.95, 0.95];
        const headingBorder: Rgb = [0.72, 0.72, 0.72];
        fillRect(contentLeft, contentTop, headingColWidth, headingRowHeight, headingFill);
        strokeRect(contentLeft, contentTop, headingColWidth, headingRowHeight, headingBorder, 0.5);
        let headingX = tableLeft;
        for (const col of cols) {
          const width = colWidths.get(col) ?? 60;
          fillRect(headingX, contentTop, width, headingRowHeight, headingFill);
          strokeRect(headingX, contentTop, width, headingRowHeight, headingBorder, 0.5);
          const label = columnLetter(col);
          const fontSize = Math.max(7, 8 * scale);
          const labelWidth = measureText(label, fontSize);
          drawText(label, headingX + Math.max(2, (width - labelWidth) / 2), contentTop + headingRowHeight - 4, "F2", fontSize, [0.25, 0.25, 0.25]);
          headingX += width;
        }
      }

      const rowTopPositions = new Map<number, number>();
      let currentTop = tableTop;
      for (const row of renderRows) {
        rowTopPositions.set(row, currentTop);
        const height = rowHeights.get(row) ?? baseRowHeight;
        if (showHeadings) {
          const headingFill: Rgb = [0.95, 0.95, 0.95];
          const headingBorder: Rgb = [0.72, 0.72, 0.72];
          fillRect(contentLeft, currentTop, headingColWidth, height, headingFill);
          strokeRect(contentLeft, currentTop, headingColWidth, height, headingBorder, 0.5);
          const label = String(row + 1);
          const fontSize = Math.max(7, Math.min(9, 8 * scale));
          const labelWidth = measureText(label, fontSize);
          drawText(
            label,
            contentLeft + headingColWidth - labelWidth - 3,
            currentTop + height / 2 + fontSize * 0.32,
            "F1",
            fontSize,
            [0.35, 0.35, 0.35],
          );
        }
        currentTop += height;
      }

      const gridColor: Rgb = [0.72, 0.72, 0.72];
      const strongBorder: Rgb = [0.2, 0.2, 0.2];
      const textColor: Rgb = [0, 0, 0];

      for (let rowPos = 0; rowPos < renderRows.length; rowPos += 1) {
        const row = renderRows[rowPos];
        const top = rowTopPositions.get(row) ?? tableTop;
        let cellX = tableLeft;
        for (let colPos = 0; colPos < cols.length; colPos += 1) {
          const col = cols[colPos];
          const key = `${row}_${col}`;
          const style = styles[key];
          let width = colWidths.get(col) ?? 60;
          let height = rowHeights.get(row) ?? baseRowHeight;

          const merge = merges.find(
            (item) => row >= item.r1 && row <= item.r2 && col >= item.c1 && col <= item.c2,
          );
          if (merge && !(merge.r1 === row && merge.c1 === col)) {
            cellX += width;
            continue;
          }
          if (merge && merge.r1 === row && merge.c1 === col) {
            let spanCols = 1;
            let spanWidth = width;
            while (
              colPos + spanCols < cols.length &&
              cols[colPos + spanCols] <= merge.c2 &&
              cols[colPos + spanCols] === cols[colPos + spanCols - 1] + 1
            ) {
              spanWidth += colWidths.get(cols[colPos + spanCols]) ?? 60;
              spanCols += 1;
            }
            width = spanWidth;
            let spanRows = 1;
            let spanHeight = height;
            while (
              rowPos + spanRows < renderRows.length &&
              renderRows[rowPos + spanRows] <= merge.r2 &&
              renderRows[rowPos + spanRows] === renderRows[rowPos + spanRows - 1] + 1
            ) {
              spanHeight += rowHeights.get(renderRows[rowPos + spanRows]) ?? baseRowHeight;
              spanRows += 1;
            }
            height = spanHeight;
          }

          const background = parseHexColor(style?.bg);
          if (background) fillRect(cellX, top, width, height, background);
          const shouldStroke = !!style?.border || !!setup.printGridlines;
          if (shouldStroke) {
            strokeRect(cellX, top, width, height, style?.border ? strongBorder : gridColor, style?.border ? 0.7 : 0.45);
          }

          const rawText = input.values[key] ?? "";
          if (rawText !== "") {
            const fontSize = cellFontSize(style, scale);
            const font = cellFont(style, !!setup.repeatHeaderRow && row === 0);
            const color = parseHexColor(style?.color) || textColor;
            const innerX = cellX + cellPadX;
            const innerTop = top + cellPadY;
            const innerWidth = Math.max(1, width - cellPadX * 2);
            const innerHeight = Math.max(1, height - cellPadY * 2);
            const lines = style?.wrap || rawText.includes("\n")
              ? wrapText(rawText, innerWidth, fontSize)
              : String(rawText).split(/\r?\n/);
            const lineHeight = fontSize * 1.2;
            const totalTextHeight = lines.length * lineHeight;
            const blockTop = innerTop + Math.max(0, (innerHeight - totalTextHeight) / 2);
            const align = style?.align || (isNumericText(rawText) ? "right" : "left");
            ops.push("q");
            ops.push(`${rectOp(innerX, innerTop, innerWidth, innerHeight)} W n`);
            for (let lineIndex = 0; lineIndex < lines.length; lineIndex += 1) {
              const line = lines[lineIndex];
              if (line === "") continue;
              const lineWidth = measureText(line, fontSize);
              let x = innerX;
              if (align === "right") x = cellX + width - cellPadX - lineWidth;
              else if (align === "center") x = cellX + (width - lineWidth) / 2;
              const baseline = blockTop + lineIndex * lineHeight + fontSize * 0.82;
              drawText(line, x, baseline, font, fontSize, color);
            }
            ops.push("Q");
          }
          cellX += colWidths.get(col) ?? 60;
        }
      }

      streams.push(ops.join("\n"));
      pageNumber += 1;
    }
  }

  return assemblePdf(pageWidth, pageHeight, streams.length > 0 ? streams : [""]);
}
