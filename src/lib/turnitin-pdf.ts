import fs from "node:fs";
import path from "node:path";
import {
  PDFDocument,
  PDFFont,
  PDFImage,
  PDFPage,
  rgb,
  pushGraphicsState,
  popGraphicsState,
  moveTo,
  lineTo,
  appendBezierCurve,
  closePath,
  fill,
  setFillingColor,
} from "pdf-lib";
import fontkit from "@pdf-lib/fontkit";
import { DocBlock, ParagraphBlock, ParsedDocx, TableBlock } from "./docx-parser";
import { AISelectionResult, SentenceSpan } from "./ai-selector";

export interface ReportMetadata {
  submitterName: string;
  submissionTitle: string;
  assignmentName: string;
  className: string;
  institutionName: string;
  submissionId: string;
  submissionDate: string;
  downloadDate: string;
  fileName: string;
  fileSizeLabel: string;
}

export interface GeneratedReportResult {
  pdfBytes: Uint8Array;
  totalPages: number;
  documentPages: number;
  wordCount: number;
  characterCount: number;
  aiScorePercent: number;
  headlineScore: string;
  highlightedWords: number;
  totalQualifyingWords: number;
}

// Exact US Letter dimensions from genuine Turnitin PDFs
const PAGE_W = 612;
const PAGE_H = 792;

// Exact content area from HSM100_Assessment3_Research_Report_20267349-v5.pdf
const CONTENT_LEFT = 93.81;
const CONTENT_RIGHT = 521.28;
const CONTENT_WIDTH = CONTENT_RIGHT - CONTENT_LEFT; // 427.47 pt
const CONTENT_TOP = 724;
const CONTENT_BOTTOM = 72;

// Exact Turnitin AI Highlight RGB extracted from /Annot /C [0.6509804, 0.88235297, 0.92156866] (#A6E1EB)
const HIGHLIGHT_COLOR = rgb(0.6509804, 0.88235297, 0.92156866);

interface LoadedAssets {
  lexendMedium: PDFFont;
  notoRegular: PDFFont;
  notoSemiBold: PDFFont;
  bodyRegular: PDFFont;
  bodyBold: PDFFont;
  bodyItalic: PDFFont;
  bodyBoldItalic: PDFFont;
  logoImg: PDFImage;
  iconAssignment: PDFImage;
  iconClass: PDFImage;
  iconInstitution: PDFImage;
}

function readPublicFile(relPath: string): Buffer | null {
  const full = path.join(process.cwd(), "public", relPath);
  if (fs.existsSync(full)) {
    return fs.readFileSync(full);
  }
  return null;
}

async function loadAssets(pdfDoc: PDFDocument): Promise<LoadedAssets> {
  pdfDoc.registerFontkit(fontkit);

  const notoRegBuf = readPublicFile("fonts/NotoSans-Regular.ttf");
  const notoSemiBuf = readPublicFile("fonts/NotoSans-SemiBold.ttf");
  const lexendBuf = readPublicFile("fonts/LexendDeca-Medium.ttf") || notoSemiBuf;
  const libRegBuf = readPublicFile("fonts/LiberationSans-Regular.ttf") || notoRegBuf;
  const libBoldBuf = readPublicFile("fonts/LiberationSans-Bold.ttf") || notoSemiBuf;
  const libItalBuf = readPublicFile("fonts/LiberationSans-Italic.ttf") || libRegBuf;
  const libBoldItalBuf = readPublicFile("fonts/LiberationSans-BoldItalic.ttf") || libBoldBuf;

  if (!notoRegBuf || !notoSemiBuf || !lexendBuf || !libRegBuf || !libBoldBuf || !libItalBuf || !libBoldItalBuf) {
    throw new Error("Required font files missing in public/fonts/");
  }

  const [
    lexendMedium,
    notoRegular,
    notoSemiBold,
    bodyRegular,
    bodyBold,
    bodyItalic,
    bodyBoldItalic,
  ] = await Promise.all([
    pdfDoc.embedFont(lexendBuf, { subset: true }),
    pdfDoc.embedFont(notoRegBuf, { subset: true }),
    pdfDoc.embedFont(notoSemiBuf, { subset: true }),
    pdfDoc.embedFont(libRegBuf, { subset: true }),
    pdfDoc.embedFont(libBoldBuf, { subset: true }),
    pdfDoc.embedFont(libItalBuf, { subset: true }),
    pdfDoc.embedFont(libBoldItalBuf, { subset: true }),
  ]);

  const logoBuf = readPublicFile("assets/turnitin-logo.png");
  const assignBuf = readPublicFile("assets/icon-assignment.png");
  const classBuf = readPublicFile("assets/icon-class.png");
  const instBuf = readPublicFile("assets/icon-institution.png");

  if (!logoBuf || !assignBuf || !classBuf || !instBuf) {
    throw new Error("Required Turnitin icon assets missing in public/assets/");
  }

  const [logoImg, iconAssignment, iconClass, iconInstitution] = await Promise.all([
    pdfDoc.embedPng(logoBuf),
    pdfDoc.embedPng(assignBuf),
    pdfDoc.embedPng(classBuf),
    pdfDoc.embedPng(instBuf),
  ]);

  return {
    lexendMedium,
    notoRegular,
    notoSemiBold,
    bodyRegular,
    bodyBold,
    bodyItalic,
    bodyBoldItalic,
    logoImg,
    iconAssignment,
    iconClass,
    iconInstitution,
  };
}

/** Ensures text contains only renderable characters without throwing font encoding errors */
function cleanText(text: string): string {
  return text
    .replace(/\u00A0/g, " ")
    .replace(/[\u200B-\u200D\uFEFF]/g, "")
    .replace(/\t/g, "    ")
    .replace(/\r/g, "");
}

function safeWidth(font: PDFFont, text: string, size: number): number {
  try {
    return font.widthOfTextAtSize(text, size);
  } catch {
    const ascii = text.replace(/[^\x20-\x7E]/g, " ");
    return font.widthOfTextAtSize(ascii, size);
  }
}

function safeDrawText(
  page: PDFPage,
  text: string,
  opts: Parameters<PDFPage["drawText"]>[1]
) {
  const cleaned = cleanText(text);
  if (!cleaned) return;
  try {
    page.drawText(cleaned, opts);
  } catch {
    const ascii = cleaned.replace(/[^\x20-\x7E\u2013\u2014\u2018\u2019\u201C\u201D\u2022]/g, " ");
    page.drawText(ascii, opts);
  }
}

/** Draws a rounded rectangle using cubic Beziers (exact match to Turnitin Caution Box) */
function drawRoundedRect(
  page: PDFPage,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number,
  fillColor: ReturnType<typeof rgb>
) {
  const k = 0.55228475 * r;
  page.pushOperators(
    pushGraphicsState(),
    setFillingColor(fillColor),
    moveTo(x, y + h - r),
    lineTo(x, y + r),
    appendBezierCurve(x, y + r - k, x + r - k, y, x + r, y),
    lineTo(x + w - r, y),
    appendBezierCurve(x + w - r + k, y, x + w, y + r - k, x + w, y + r),
    lineTo(x + w, y + h - r),
    appendBezierCurve(x + w, y + h - r + k, x + w - r + k, y + h, x + w - r, y + h),
    lineTo(x + r, y + h),
    appendBezierCurve(x + r - k, y + h, x, y + h - r + k, x, y + h - r),
    closePath(),
    fill(),
    popGraphicsState()
  );
}

/** Draws Turnitin's signature pill-ended cyan AI highlight bar (#A6E1EB) */
function drawPillHighlight(
  page: PDFPage,
  x0: number,
  x1: number,
  baselineY: number,
  fontSize: number
) {
  const yBot = baselineY - fontSize * 0.24;
  const yTop = baselineY + fontSize * 0.92;
  const h = yTop - yBot;
  const cap = Math.min(2.72, h * 0.24);

  page.pushOperators(
    pushGraphicsState(),
    setFillingColor(HIGHLIGHT_COLOR),
    moveTo(x0, yBot),
    appendBezierCurve(x0 - cap, yBot + h * 0.24, x0 - cap, yTop - h * 0.24, x0, yTop),
    lineTo(x1, yTop),
    appendBezierCurve(x1 + cap, yTop - h * 0.24, x1 + cap, yBot + h * 0.24, x1, yBot),
    closePath(),
    fill(),
    popGraphicsState()
  );
}

/** Stamps Turnitin's exact top & bottom chrome onto any page */
function stampTurnitinChrome(
  page: PDFPage,
  pageNumber: number,
  totalPages: number,
  sectionLabel: "Cover Page" | "Overview" | "AI Writing Submission",
  submissionId: string,
  assets: LoadedAssets
) {
  const labelText = `Page ${pageNumber} of ${totalPages} - ${sectionLabel}`;
  const subIdText = `Submission ID   ${submissionId}`;
  const chromeColor = rgb(0.14, 0.14, 0.14);
  const chromeSize = 6.032;

  const subIdWidth = safeWidth(assets.notoRegular, subIdText, chromeSize);
  const subIdX = 575.81 - subIdWidth;

  // Top Header Chrome
  page.drawImage(assets.logoImg, {
    x: 36.19,
    y: 753.61,
    width: 50.31,
    height: 15.35,
  });
  safeDrawText(page, labelText, {
    x: 107.01,
    y: 757.91,
    size: chromeSize,
    font: assets.notoRegular,
    color: chromeColor,
  });
  safeDrawText(page, subIdText, {
    x: subIdX,
    y: 757.91,
    size: chromeSize,
    font: assets.notoRegular,
    color: chromeColor,
  });

  // Bottom Footer Chrome
  page.drawImage(assets.logoImg, {
    x: 36.19,
    y: 29.61,
    width: 50.31,
    height: 15.35,
  });
  safeDrawText(page, labelText, {
    x: 107.01,
    y: 33.91,
    size: chromeSize,
    font: assets.notoRegular,
    color: chromeColor,
  });
  safeDrawText(page, subIdText, {
    x: subIdX,
    y: 33.91,
    size: chromeSize,
    font: assets.notoRegular,
    color: chromeColor,
  });
}

/** Renders Page 1 — Exact Turnitin Cover Page */
function drawCoverPage(
  page: PDFPage,
  meta: ReportMetadata,
  stats: { docPages: number; words: number; chars: number },
  totalPages: number,
  assets: LoadedAssets
) {
  const darkHeading = rgb(0.098, 0.098, 0.098);
  const metaIconText = rgb(0.4, 0.4, 0.4);
  const labelGray = rgb(0.388, 0.388, 0.388);
  const valueDark = rgb(0.067, 0.067, 0.067);

  // Submitter Name & Submission Title
  safeDrawText(page, meta.submitterName || "Student Name", {
    x: 36.31,
    y: 468.02,
    size: 19.97,
    font: assets.lexendMedium,
    color: darkHeading,
  });
  safeDrawText(page, meta.submissionTitle || "Submission", {
    x: 36.38,
    y: 438.1,
    size: 16.9,
    font: assets.lexendMedium,
    color: darkHeading,
  });

  // Assignment / Class / Institution icon rows
  page.drawImage(assets.iconAssignment, {
    x: 36.29,
    y: 414.52,
    width: 12.43,
    height: 12.43,
  });
  safeDrawText(page, meta.assignmentName || "Quick Submit", {
    x: 56.0,
    y: 417.99,
    size: 8.01,
    font: assets.notoRegular,
    color: metaIconText,
  });

  page.drawImage(assets.iconClass, {
    x: 36.91,
    y: 399.18,
    width: 11.19,
    height: 11.19,
  });
  safeDrawText(page, meta.className || "Quick Submit", {
    x: 56.0,
    y: 402.09,
    size: 8.01,
    font: assets.notoRegular,
    color: metaIconText,
  });

  page.drawImage(assets.iconInstitution, {
    x: 36.79,
    y: 383.06,
    width: 11.97,
    height: 11.97,
  });
  safeDrawText(page, meta.institutionName || "University", {
    x: 56.0,
    y: 386.14,
    size: 8.01,
    font: assets.notoRegular,
    color: metaIconText,
  });

  // Horizontal Divider
  page.drawRectangle({
    x: 36.19,
    y: 366.56,
    width: 537.97,
    height: 0.49,
    color: rgb(0.812, 0.812, 0.812),
  });

  // Document Details heading
  safeDrawText(page, "Document Details", {
    x: 36.35,
    y: 338.46,
    size: 9.58,
    font: assets.notoSemiBold,
    color: darkHeading,
  });

  // Left Metadata Stack
  const detailRows: Array<[string, string, number, number]> = [
    ["Submission ID", meta.submissionId, 312.03, 297.86],
    ["Submission Date", meta.submissionDate, 275.84, 261.67],
    ["Download Date", meta.downloadDate, 240.19, 226.03],
    ["File Name", meta.fileName, 204.55, 190.38],
    ["File Size", meta.fileSizeLabel, 168.9, 154.74],
  ];

  for (const [label, value, labelY, valueY] of detailRows) {
    safeDrawText(page, label, {
      x: 36.19,
      y: labelY,
      size: 6.96,
      font: assets.notoSemiBold,
      color: labelGray,
    });
    safeDrawText(page, value, {
      x: 36.74,
      y: valueY,
      size: 6.85,
      font: assets.notoSemiBold,
      color: valueDark,
    });
  }

  // Right Stats Box (#F8F8F8)
  const pagesStr = `${stats.docPages.toLocaleString("en-US")} ${stats.docPages === 1 ? "Page" : "Pages"}`;
  const wordsStr = `${stats.words.toLocaleString("en-US")} Words`;
  const charsStr = `${stats.chars.toLocaleString("en-US")} Characters`;

  const maxStatW = Math.max(
    safeWidth(assets.notoSemiBold, pagesStr, 6.96),
    safeWidth(assets.notoSemiBold, wordsStr, 6.96),
    safeWidth(assets.notoSemiBold, charsStr, 6.96)
  );
  const boxWidth = Math.max(88.84, maxStatW + 26);

  page.drawRectangle({
    x: 403.06,
    y: 243.72,
    width: boxWidth,
    height: 77.87,
    color: rgb(0.973, 0.973, 0.973),
  });

  safeDrawText(page, pagesStr, {
    x: 415.05,
    y: 300.03,
    size: 6.96,
    font: assets.notoSemiBold,
    color: valueDark,
  });
  safeDrawText(page, wordsStr, {
    x: 415.05,
    y: 278.1,
    size: 6.96,
    font: assets.notoSemiBold,
    color: valueDark,
  });
  safeDrawText(page, charsStr, {
    x: 415.05,
    y: 256.16,
    size: 6.96,
    font: assets.notoSemiBold,
    color: valueDark,
  });

  stampTurnitinChrome(page, 1, totalPages, "Cover Page", meta.submissionId, assets);
}

/** Renders Page 2 — Exact 2026 Consolidated Turnitin Overview Page */
function drawOverviewPage(
  page: PDFPage,
  meta: ReportMetadata,
  aiSelection: AISelectionResult,
  totalPages: number,
  assets: LoadedAssets
) {
  const dividerGray = rgb(0.8, 0.8, 0.8);
  const headingDark = rgb(0.098, 0.098, 0.098);
  const bodyDark = rgb(0.067, 0.067, 0.067);
  const cautionText = rgb(0.176, 0.176, 0.176);
  const mutedGray = rgb(0.388, 0.388, 0.388);

  // Top Divider
  page.drawRectangle({
    x: 36.03,
    y: 731.66,
    width: 540.16,
    height: 0.36,
    color: dividerGray,
  });

  // Left Headline Score
  safeDrawText(page, `${aiSelection.headlineScore} detected as AI`, {
    x: 36.03,
    y: 694.0,
    size: 17.0,
    font: assets.lexendMedium,
    color: headingDark,
  });

  // Subtext under score
  safeDrawText(
    page,
    "The percentage indicates the combined amount of likely AI-generated text as",
    {
      x: 36.03,
      y: 684.0,
      size: 7.0,
      font: assets.notoRegular,
      color: bodyDark,
    }
  );
  safeDrawText(
    page,
    "well as likely AI-generated text that was also likely revised by AI.",
    {
      x: 36.03,
      y: 673.98,
      size: 7.0,
      font: assets.notoRegular,
      color: bodyDark,
    }
  );

  // Right Caution Rounded Box (#D5E7F7)
  drawRoundedRect(
    page,
    306.27,
    659.54,
    273.85,
    56.13,
    3.37,
    rgb(0.835, 0.906, 0.969)
  );

  safeDrawText(page, "Caution: Review required.", {
    x: 318.32,
    y: 699.99,
    size: 6.0,
    font: assets.notoSemiBold,
    color: cautionText,
  });

  safeDrawText(
    page,
    "It is essential to understand the limitations of AI detection before making decisions",
    {
      x: 318.1,
      y: 684.01,
      size: 6.0,
      font: assets.notoRegular,
      color: cautionText,
    }
  );
  safeDrawText(
    page,
    "about a student\u2019s work. We encourage you to learn more about Turnitin\u2019s AI detection",
    {
      x: 318.1,
      y: 675.98,
      size: 6.0,
      font: assets.notoRegular,
      color: cautionText,
    }
  );
  safeDrawText(page, "capabilities before using the tool.", {
    x: 318.1,
    y: 667.96,
    size: 6.0,
    font: assets.notoRegular,
    color: cautionText,
  });

  // Divider 2
  page.drawRectangle({
    x: 36.03,
    y: 643.38,
    width: 540.16,
    height: 0.36,
    color: dividerGray,
  });

  // Exact Vector Robot Badge from Turnitin PDF content stream
  const badgeCyan = rgb(0.435, 0.788, 0.831); // #6FC9D4
  const robotDark = rgb(0.176, 0.176, 0.176); // #2D2D2D
  const eyeCyan = rgb(0.451, 0.773, 0.847);   // #73C5D8

  page.drawCircle({ x: 41.28, y: 617.44, size: 6.13, color: badgeCyan });
  page.drawCircle({ x: 41.28, y: 620.89, size: 0.98, color: robotDark });
  page.drawRectangle({ x: 40.79, y: 619.07, width: 0.98, height: 1.32, color: robotDark });
  page.drawRectangle({ x: 36.9, y: 615.77, width: 1.32, height: 2.43, color: robotDark });
  page.drawRectangle({ x: 44.35, y: 615.77, width: 1.32, height: 2.43, color: robotDark });
  page.drawRectangle({ x: 38.11, y: 613.33, width: 6.34, height: 6.09, color: robotDark });
  page.drawCircle({ x: 40.07, y: 617.78, size: 0.49, color: eyeCyan });
  page.drawCircle({ x: 42.5, y: 617.78, size: 0.49, color: eyeCyan });
  page.drawRectangle({ x: 39.82, y: 615.04, width: 2.93, height: 0.73, color: eyeCyan });

  // Breakdown label row: "{score} AI-generated"
  const scoreText = aiSelection.breakdownScore;
  safeDrawText(page, scoreText, {
    x: 52.01,
    y: 618.0,
    size: 7.0,
    font: assets.notoSemiBold,
    color: bodyDark,
  });
  const scoreW = safeWidth(assets.notoSemiBold, scoreText, 7.0);
  safeDrawText(page, "AI-generated", {
    x: 52.01 + scoreW + 2.75,
    y: 618.0,
    size: 7.0,
    font: assets.notoRegular,
    color: bodyDark,
  });
  safeDrawText(page, "Likely generated or likely generated and revised by AI.", {
    x: 52.08,
    y: 608.0,
    size: 7.0,
    font: assets.notoRegular,
    color: mutedGray,
  });

  // Divider 3
  page.drawRectangle({
    x: 36.03,
    y: 591.06,
    width: 540.16,
    height: 0.36,
    color: dividerGray,
  });

  // Disclaimer Block (verbatim)
  safeDrawText(page, "Disclaimer", {
    x: 36.03,
    y: 567.99,
    size: 6.0,
    font: assets.notoSemiBold,
    color: mutedGray,
  });

  const disclaimerLines = [
    "Our AI writing assessment is designed to help educators identify text that might be prepared by a generative AI tool. Our AI writing assessment may not always be accurate (it may misidentify",
    "writing that is likely human generated as AI generated and likely AI generated as human generated) so it should not be used as the sole basis for adverse actions against a student. It takes",
    "further scrutiny and human judgment in conjunction with an organization's application of its specific academic policies to determine whether any academic misconduct has occurred.",
  ];
  const disclaimerYs = [559.99, 551.96, 543.94];
  for (let i = 0; i < disclaimerLines.length; i++) {
    safeDrawText(page, disclaimerLines[i], {
      x: 36.03,
      y: disclaimerYs[i],
      size: 6.0,
      font: assets.notoRegular,
      color: mutedGray,
    });
  }

  // Bottom Divider
  page.drawRectangle({
    x: 36.03,
    y: 526.76,
    width: 540.16,
    height: 0.36,
    color: dividerGray,
  });

  stampTurnitinChrome(page, 2, totalPages, "Overview", meta.submissionId, assets);
}

interface StyledWord {
  text: string;
  bold: boolean;
  italic: boolean;
  fontSize: number;
  highlighted: boolean;
  color: ReturnType<typeof rgb>;
}

function hexToRgb(hex?: string) {
  if (!hex || hex.length !== 6) return rgb(0, 0, 0);
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  if ([r, g, b].some((v) => Number.isNaN(v))) return rgb(0, 0, 0);
  return rgb(r, g, b);
}

function pickBodyFont(assets: LoadedAssets, bold: boolean, italic: boolean): PDFFont {
  if (bold && italic) return assets.bodyBoldItalic;
  if (bold) return assets.bodyBold;
  if (italic) return assets.bodyItalic;
  return assets.bodyRegular;
}

/** Builds per-word styled tokens mapped cleanly to sentence highlight flags */
function buildParagraphWords(
  para: ParagraphBlock,
  sentences: SentenceSpan[],
  highlightedIds: Set<string>
): StyledWord[] {
  const baseFontSize =
    para.headingLevel === 1
      ? 14.0
      : para.headingLevel === 2
        ? 12.23
        : para.headingLevel === 3
          ? 11.2
          : para.headingLevel === 4
            ? 10.5
            : para.inReferences
              ? 9.6
              : 10.35;

  const isHeading = para.headingLevel > 0;

  // Map each character index in plainText to highlighted boolean
  const charHighlighted = new Uint8Array(para.plainText.length);
  if (para.qualifyingForAI && sentences.length > 0) {
    for (const s of sentences) {
      if (highlightedIds.has(s.id)) {
        for (let i = s.startChar; i < Math.min(s.endChar, charHighlighted.length); i++) {
          charHighlighted[i] = 1;
        }
      }
    }
  }

  // Also map run formatting (bold/italic/color) approximately across plainText
  const runMeta: Array<{ end: number; bold: boolean; italic: boolean; color: ReturnType<typeof rgb> }> = [];
  let cursor = 0;
  for (const run of para.runs) {
    const t = run.isLineBreak ? " " : run.text.replace(/\s+/g, " ");
    cursor += t.length;
    runMeta.push({
      end: cursor,
      bold: isHeading || run.bold,
      italic: run.italic,
      color: hexToRgb(run.color),
    });
  }

  const getStyleAt = (charIdx: number) => {
    for (const rm of runMeta) {
      if (charIdx < rm.end) return rm;
    }
    return { bold: isHeading, italic: false, color: rgb(0, 0, 0) };
  };

  const words: StyledWord[] = [];
  const regex = /\S+/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(para.plainText)) !== null) {
    const start = match.index;
    const mid = start + Math.floor(match[0].length / 2);
    const style = getStyleAt(mid);
    const highlighted = charHighlighted[Math.min(mid, charHighlighted.length - 1)] === 1;
    words.push({
      text: match[0],
      bold: style.bold,
      italic: style.italic,
      fontSize: baseFontSize,
      highlighted,
      color: style.color,
    });
  }

  return words;
}

function wrapTableCellText(
  text: string,
  font: PDFFont,
  fontSize: number,
  maxWidth: number
): string[] {
  const words = cleanText(text).split(/\s+/).filter(Boolean);
  if (words.length === 0) return [""];
  const lines: string[] = [];
  let cur = words[0];

  for (let i = 1; i < words.length; i++) {
    const candidate = `${cur} ${words[i]}`;
    if (safeWidth(font, candidate, fontSize) <= maxWidth) {
      cur = candidate;
    } else {
      lines.push(cur);
      cur = words[i];
    }
  }
  lines.push(cur);
  return lines;
}

/**
 * Generates the complete Turnitin AI Writing Report PDF (Pages 1..N)
 */
export async function generateTurnitinReportPdf(
  parsed: ParsedDocx,
  aiSelection: AISelectionResult,
  meta: ReportMetadata
): Promise<GeneratedReportResult> {
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(`${meta.fileName} - Turnitin AI Writing Report`);
  pdfDoc.setAuthor("Turnitin");
  pdfDoc.setProducer("Turnitin AI Writing Report Engine");
  pdfDoc.setCreationDate(new Date());

  const assets = await loadAssets(pdfDoc);

  // Reserve Page 1 (Cover) and Page 2 (Overview); render them after we know totalPages
  const coverPage = pdfDoc.addPage([PAGE_W, PAGE_H]);
  const overviewPage = pdfDoc.addPage([PAGE_W, PAGE_H]);

  // Render Submission Pages (Pages 3..N)
  const submissionPages: PDFPage[] = [];
  let currentPage: PDFPage | null = null;
  let cursorY = CONTENT_TOP;

  const startNewSubmissionPage = (isFirstDocPage = false) => {
    const page = pdfDoc.addPage([PAGE_W, PAGE_H]);
    submissionPages.push(page);
    currentPage = page;
    cursorY = CONTENT_TOP;

    // Draw student's running header & horizontal rule on pages >= 2 (just like Turnitin report)
    if (!isFirstDocPage && parsed.runningHeader) {
      const hdrText = cleanText(parsed.runningHeader).slice(0, 95);
      const hdrW = safeWidth(assets.bodyRegular, hdrText, 8.47);
      safeDrawText(page, hdrText, {
        x: Math.max(CONTENT_LEFT, CONTENT_RIGHT - hdrW),
        y: 748.4,
        size: 8.47,
        font: assets.bodyRegular,
        color: rgb(0, 0, 0),
      });
      page.drawLine({
        start: { x: CONTENT_LEFT, y: 742.5 },
        end: { x: CONTENT_RIGHT, y: 742.5 },
        thickness: 0.47,
        color: rgb(0, 0, 0),
      });
    }

    // Draw student page number at bottom center on pages >= 2
    if (!isFirstDocPage) {
      const docPageNum = submissionPages.length;
      const footerLabel = parsed.runningFooter
        ? `${cleanText(parsed.runningFooter).slice(0, 60)} | Page ${docPageNum}`
        : `Page ${docPageNum}`;
      const fw = safeWidth(assets.bodyRegular, footerLabel, 8.47);
      safeDrawText(page, footerLabel, {
        x: (PAGE_W - fw) / 2,
        y: 34.0,
        size: 8.47,
        font: assets.bodyRegular,
        color: rgb(0.15, 0.15, 0.15),
      });
    }

    return page;
  };

  startNewSubmissionPage(true);

  const ensureSpace = (neededPt: number) => {
    if (cursorY - neededPt < CONTENT_BOTTOM) {
      startNewSubmissionPage(false);
    }
  };

  const renderParagraph = (para: ParagraphBlock) => {
    const sentences = aiSelection.sentencesByParagraph.get(para.id) || [];
    const words = buildParagraphWords(para, sentences, aiSelection.highlightedIds);
    if (words.length === 0) return;

    const baseSize = words[0].fontSize;
    const lineHeight =
      para.headingLevel > 0
        ? baseSize * 1.45
        : para.inReferences
          ? 14.5
          : 17.83; // exact 17.83pt line leading from HSM100 report!

    const indentLeft = para.isListItem ? 18 + para.listLevel * 14 : 0;
    const hangingIndent = para.inReferences ? 24 : 0;
    const firstLineLeft = CONTENT_LEFT + indentLeft;
    const wrapLineLeft = CONTENT_LEFT + indentLeft + hangingIndent;

    // Paragraph space before
    const spaceBefore =
      para.headingLevel > 0
        ? Math.max(10, para.spaceBeforePt)
        : Math.min(12, para.spaceBeforePt);
    if (cursorY < CONTENT_TOP - 4) {
      cursorY -= spaceBefore;
    }

    // Word-wrap into lines
    interface WrappedLine {
      tokens: StyledWord[];
      widths: number[];
      spaceW: number;
      lineLeft: number;
      maxW: number;
      isLast: boolean;
    }

    const lines: WrappedLine[] = [];
    let curTokens: StyledWord[] = [];
    let curWidths: number[] = [];
    let curWidth = 0;

    const getLineGeometry = (lineIdx: number) => {
      const left = lineIdx === 0 ? firstLineLeft : wrapLineLeft;
      return { left, maxW: CONTENT_RIGHT - left };
    };

    const spaceW = safeWidth(assets.bodyRegular, " ", baseSize);

    for (const w of words) {
      const font = pickBodyFont(assets, w.bold, w.italic);
      const ww = safeWidth(font, w.text, w.fontSize);
      const geom = getLineGeometry(lines.length);
      const projected = curTokens.length === 0 ? ww : curWidth + spaceW + ww;

      if (curTokens.length > 0 && projected > geom.maxW) {
        lines.push({
          tokens: curTokens,
          widths: curWidths,
          spaceW,
          lineLeft: geom.left,
          maxW: geom.maxW,
          isLast: false,
        });
        curTokens = [w];
        curWidths = [ww];
        curWidth = ww;
      } else {
        curTokens.push(w);
        curWidths.push(ww);
        curWidth = projected;
      }
    }

    if (curTokens.length > 0) {
      const geom = getLineGeometry(lines.length);
      lines.push({
        tokens: curTokens,
        widths: curWidths,
        spaceW,
        lineLeft: geom.left,
        maxW: geom.maxW,
        isLast: true,
      });
    }

    // Keep heading with at least 2 lines below
    if (para.headingLevel > 0) {
      ensureSpace(lineHeight * (lines.length + 2));
    }

    for (let lIdx = 0; lIdx < lines.length; lIdx++) {
      ensureSpace(lineHeight);
      const page = currentPage!;
      const line = lines[lIdx];
      const baselineY = cursorY - baseSize;

      // Calculate x positions for each word token
      const totalWordsW = line.widths.reduce((a, b) => a + b, 0);
      const gaps = Math.max(1, line.tokens.length - 1);
      const naturalW = totalWordsW + (line.tokens.length - 1) * line.spaceW;

      let startX = line.lineLeft;
      let gapW = line.spaceW;

      if (para.align === "center") {
        startX = line.lineLeft + Math.max(0, (line.maxW - naturalW) / 2);
      } else if (para.align === "right") {
        startX = line.lineLeft + Math.max(0, line.maxW - naturalW);
      } else if (
        para.align === "justify" &&
        !line.isLast &&
        line.tokens.length > 1 &&
        para.headingLevel === 0 &&
        !para.inReferences
      ) {
        const extra = line.maxW - totalWordsW;
        const candidateGap = extra / gaps;
        if (candidateGap <= line.spaceW * 2.8) {
          gapW = candidateGap;
        }
      }

      // Compute token x bounds
      const positions: Array<{ x0: number; x1: number; token: StyledWord }> = [];
      let x = startX;
      for (let t = 0; t < line.tokens.length; t++) {
        const w = line.widths[t];
        positions.push({ x0: x, x1: x + w, token: line.tokens[t] });
        x += w + gapW;
      }

      // PASS 1: Draw contiguous pill-capped cyan highlight spans BEFORE text
      let runStart: number | null = null;
      let runEnd = 0;
      for (let t = 0; t < positions.length; t++) {
        const pos = positions[t];
        if (pos.token.highlighted) {
          if (runStart === null) runStart = pos.x0;
          runEnd = pos.x1;
        } else if (runStart !== null) {
          drawPillHighlight(page, runStart, runEnd, baselineY, baseSize);
          runStart = null;
        }
      }
      if (runStart !== null) {
        drawPillHighlight(page, runStart, runEnd, baselineY, baseSize);
      }

      // Draw bullet dot for list items on first line
      if (para.isListItem && lIdx === 0) {
        safeDrawText(page, "\u2022", {
          x: line.lineLeft - 11,
          y: baselineY,
          size: baseSize,
          font: assets.bodyRegular,
          color: rgb(0, 0, 0),
        });
      }

      // PASS 2: Draw crisp text tokens on top of highlights
      for (const pos of positions) {
        const font = pickBodyFont(assets, pos.token.bold, pos.token.italic);
        safeDrawText(page, pos.token.text, {
          x: pos.x0,
          y: baselineY,
          size: pos.token.fontSize,
          font,
          color: pos.token.color,
        });
      }

      cursorY -= lineHeight;
    }

    const spaceAfter =
      para.headingLevel > 0
        ? 5
        : para.inReferences
          ? 7
          : Math.max(6, Math.min(12, para.spaceAfterPt));
    cursorY -= spaceAfter;
  };

  const renderTable = (table: TableBlock) => {
    const colCount = Math.max(...table.rows.map((r) => r.length));
    if (colCount <= 0) return;
    const colW = CONTENT_WIDTH / colCount;
    const cellPadX = 5;
    const cellPadY = 4.5;
    const fontSize = colCount >= 5 ? 8.2 : 9.0;
    const lineH = fontSize * 1.32;

    cursorY -= 4;

    for (let rIdx = 0; rIdx < table.rows.length; rIdx++) {
      const row = table.rows[rIdx];
      const wrappedCells = row.map((cell) => {
        const font = cell.bold ? assets.bodyBold : assets.bodyRegular;
        return wrapTableCellText(cell.text, font, fontSize, Math.max(20, colW - cellPadX * 2));
      });
      const maxLines = Math.max(1, ...wrappedCells.map((c) => c.length));
      const rowH = maxLines * lineH + cellPadY * 2;

      ensureSpace(rowH + 4);
      const page = currentPage!;
      const rowTop = cursorY;
      const rowBottom = rowTop - rowH;

      for (let cIdx = 0; cIdx < colCount; cIdx++) {
        const cell = row[cIdx];
        const cellX = CONTENT_LEFT + cIdx * colW;
        const lines = wrappedCells[cIdx] || [""];

        // Cell shading
        if (cell?.shadingHex) {
          page.drawRectangle({
            x: cellX,
            y: rowBottom,
            width: colW,
            height: rowH,
            color: hexToRgb(cell.shadingHex),
          });
        } else if (rIdx === 0 && table.hasHeaderRow) {
          page.drawRectangle({
            x: cellX,
            y: rowBottom,
            width: colW,
            height: rowH,
            color: rgb(0.94, 0.95, 0.96),
          });
        }

        // Cell border
        page.drawRectangle({
          x: cellX,
          y: rowBottom,
          width: colW,
          height: rowH,
          borderColor: rgb(0.75, 0.75, 0.75),
          borderWidth: 0.5,
        });

        // Cell text
        const font = cell?.bold ? assets.bodyBold : assets.bodyRegular;
        for (let li = 0; li < lines.length; li++) {
          const textY = rowTop - cellPadY - fontSize - li * lineH;
          safeDrawText(page, lines[li], {
            x: cellX + cellPadX,
            y: textY,
            size: fontSize,
            font,
            color: rgb(0, 0, 0),
          });
        }
      }

      cursorY = rowBottom;
    }

    cursorY -= 10;
  };

  for (const block of parsed.blocks) {
    if (block.kind === "page-break") {
      // Only break if current page already has content
      if (cursorY < CONTENT_TOP - 15) {
        startNewSubmissionPage(false);
      }
    } else if (block.kind === "paragraph") {
      renderParagraph(block);
    } else if (block.kind === "table") {
      renderTable(block);
    }
  }

  const documentPages = submissionPages.length;
  const totalPages = documentPages + 2;

  // Stamp Turnitin chrome on all Submission pages (Pages 3..N)
  for (let i = 0; i < submissionPages.length; i++) {
    stampTurnitinChrome(
      submissionPages[i],
      i + 3,
      totalPages,
      "AI Writing Submission",
      meta.submissionId,
      assets
    );
  }

  // Draw Page 1 (Cover Page) & Page 2 (Overview) now that exact totalPages is known
  drawCoverPage(
    coverPage,
    meta,
    {
      docPages: documentPages,
      words: parsed.wordCount,
      chars: parsed.characterCount,
    },
    totalPages,
    assets
  );

  drawOverviewPage(overviewPage, meta, aiSelection, totalPages, assets);

  const pdfBytes = await pdfDoc.save({ useObjectStreams: true });

  return {
    pdfBytes,
    totalPages,
    documentPages,
    wordCount: parsed.wordCount,
    characterCount: parsed.characterCount,
    aiScorePercent: aiSelection.scorePercent,
    headlineScore: aiSelection.headlineScore,
    highlightedWords: aiSelection.highlightedWords,
    totalQualifyingWords: aiSelection.totalQualifyingWords,
  };
}
