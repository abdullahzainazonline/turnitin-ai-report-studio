import JSZip from "jszip";
import { XMLParser } from "fast-xml-parser";

export interface TextRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontSize?: number; // in pt
  color?: string; // 6-char hex without #
  isPageBreak?: boolean;
  isLineBreak?: boolean;
}

export interface ParagraphBlock {
  kind: "paragraph";
  id: string;
  runs: TextRun[];
  plainText: string;
  styleId: string;
  headingLevel: 0 | 1 | 2 | 3 | 4;
  align: "left" | "center" | "right" | "justify";
  isListItem: boolean;
  listLevel: number;
  pageBreakBefore: boolean;
  spaceBeforePt: number;
  spaceAfterPt: number;
  inReferences: boolean;
  isCoverPage: boolean;
  qualifyingForAI: boolean;
}

export interface TableCell {
  text: string;
  bold: boolean;
  align: "left" | "center" | "right";
  shadingHex?: string;
}

export interface TableBlock {
  kind: "table";
  id: string;
  rows: TableCell[][];
  hasHeaderRow: boolean;
  isCoverPage: boolean;
}

export interface PageBreakBlock {
  kind: "page-break";
  id: string;
}

export type DocBlock = ParagraphBlock | TableBlock | PageBreakBlock;

export interface ParsedDocx {
  blocks: DocBlock[];
  runningHeader: string;
  runningFooter: string;
  wordCount: number;
  characterCount: number;
  inferredTitle: string;
}

type OrderedNode = Record<string, unknown>;

const xmlParser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  trimValues: false,
  parseTagValue: false,
});

function getChildren(node: OrderedNode, tag: string): OrderedNode[] {
  const val = node[tag];
  return Array.isArray(val) ? (val as OrderedNode[]) : [];
}

function getAttrs(node: OrderedNode): Record<string, string> {
  return (node[":@"] as Record<string, string>) || {};
}

function findChild(children: OrderedNode[], tag: string): OrderedNode | undefined {
  return children.find((c) => Object.prototype.hasOwnProperty.call(c, tag));
}

function findAllChildren(children: OrderedNode[], tag: string): OrderedNode[] {
  return children.filter((c) => Object.prototype.hasOwnProperty.call(c, tag));
}

function extractRawText(nodes: OrderedNode[]): string {
  let out = "";
  for (const node of nodes) {
    if ("#text" in node) {
      out += String(node["#text"]);
      continue;
    }
    for (const key of Object.keys(node)) {
      if (key === ":@") continue;
      if (key === "w:tab") {
        out += " ";
      } else if (key === "w:br") {
        out += "\n";
      } else if (Array.isArray(node[key])) {
        out += extractRawText(node[key] as OrderedNode[]);
      }
    }
  }
  return out;
}

function parseBoolProp(rPrChildren: OrderedNode[], tag: string): boolean {
  const prop = findChild(rPrChildren, tag);
  if (!prop) return false;
  const attrs = getAttrs(prop);
  const val = attrs["@_w:val"];
  if (val === "0" || val === "false" || val === "none") return false;
  return true;
}

function parseRun(runNode: OrderedNode): TextRun[] {
  const children = getChildren(runNode, "w:r");
  const rPr = findChild(children, "w:rPr");
  const rPrChildren = rPr ? getChildren(rPr, "w:rPr") : [];

  const bold = parseBoolProp(rPrChildren, "w:b");
  const italic = parseBoolProp(rPrChildren, "w:i");
  const underline = parseBoolProp(rPrChildren, "w:u");

  let fontSize: number | undefined;
  const szNode = findChild(rPrChildren, "w:sz");
  if (szNode) {
    const val = parseFloat(getAttrs(szNode)["@_w:val"] || "");
    if (!Number.isNaN(val) && val > 0) {
      fontSize = val / 2;
    }
  }

  let color: string | undefined;
  const colorNode = findChild(rPrChildren, "w:color");
  if (colorNode) {
    const val = getAttrs(colorNode)["@_w:val"];
    if (val && /^[0-9A-Fa-f]{6}$/.test(val)) {
      color = val.toUpperCase();
    }
  }

  const runs: TextRun[] = [];
  let textBuf = "";

  const flush = () => {
    if (textBuf.length > 0) {
      runs.push({ text: textBuf, bold, italic, underline, fontSize, color });
      textBuf = "";
    }
  };

  for (const child of children) {
    if ("w:t" in child) {
      const tChildren = getChildren(child, "w:t");
      for (const tc of tChildren) {
        if ("#text" in tc) {
          textBuf += String(tc["#text"]);
        }
      }
    } else if ("w:tab" in child) {
      textBuf += "    ";
    } else if ("w:br" in child) {
      const brType = getAttrs(child)["@_w:type"];
      flush();
      if (brType === "page") {
        runs.push({
          text: "",
          bold: false,
          italic: false,
          underline: false,
          isPageBreak: true,
        });
      } else {
        runs.push({
          text: "",
          bold: false,
          italic: false,
          underline: false,
          isLineBreak: true,
        });
      }
    } else if ("w:noBreakHyphen" in child) {
      textBuf += "-";
    } else if ("w:softHyphen" in child) {
      // skip soft hyphen
    }
  }
  flush();
  return runs;
}

function detectHeadingLevel(styleId: string, runs: TextRun[], plainText: string): 0 | 1 | 2 | 3 | 4 {
  const s = styleId.toLowerCase();
  if (s === "title" || s === "heading1" || s === "heading 1" || s === "h1") return 1;
  if (s === "subtitle" || s === "heading2" || s === "heading 2" || s === "h2") return 2;
  if (s === "heading3" || s === "heading 3" || s === "h3") return 3;
  if (s === "heading4" || s === "heading 4" || s === "h4") return 4;

  const trimmed = plainText.trim();
  const wordCount = trimmed.split(/\s+/).filter(Boolean).length;
  if (trimmed.length > 0 && wordCount <= 14 && runs.length > 0) {
    const allBold = runs.filter((r) => r.text.trim().length > 0).every((r) => r.bold);
    const maxSz = Math.max(...runs.map((r) => r.fontSize || 10.5));
    if (allBold && maxSz >= 13.5) return 1;
    if (allBold && maxSz >= 11.5 && !/[.,;]$/.test(trimmed)) return 2;
    if (allBold && /^(\d+\.(\d+\.)*\s+|Section\s+\d+|References|Bibliography|Conclusion|Introduction|Abstract)/i.test(trimmed)) {
      return /^\d+\.\d+/.test(trimmed) ? 3 : 2;
    }
  }
  return 0;
}

function parseParagraph(
  pNode: OrderedNode,
  index: number,
  state: { inReferences: boolean; isCoverPage: boolean }
): DocBlock[] {
  const children = getChildren(pNode, "w:p");
  const pPr = findChild(children, "w:pPr");
  const pPrChildren = pPr ? getChildren(pPr, "w:pPr") : [];

  const pStyleNode = findChild(pPrChildren, "w:pStyle");
  const styleId = pStyleNode ? getAttrs(pStyleNode)["@_w:val"] || "" : "";

  const jcNode = findChild(pPrChildren, "w:jc");
  const jcVal = jcNode ? (getAttrs(jcNode)["@_w:val"] || "left").toLowerCase() : "left";
  const align: ParagraphBlock["align"] =
    jcVal === "center"
      ? "center"
      : jcVal === "right"
        ? "right"
        : jcVal === "both" || jcVal === "distribute"
          ? "justify"
          : "left";

  const numPrNode = findChild(pPrChildren, "w:numPr");
  const isListItem = Boolean(numPrNode);
  let listLevel = 0;
  if (numPrNode) {
    const ilvlNode = findChild(getChildren(numPrNode, "w:numPr"), "w:ilvl");
    if (ilvlNode) {
      listLevel = parseInt(getAttrs(ilvlNode)["@_w:val"] || "0", 10) || 0;
    }
  }

  const pageBreakBefore = parseBoolProp(pPrChildren, "w:pageBreakBefore");

  let spaceBeforePt = 0;
  let spaceAfterPt = 6;
  const spacingNode = findChild(pPrChildren, "w:spacing");
  if (spacingNode) {
    const attrs = getAttrs(spacingNode);
    if (attrs["@_w:before"]) {
      const twips = parseFloat(attrs["@_w:before"]);
      if (!Number.isNaN(twips)) spaceBeforePt = Math.min(32, twips / 20);
    }
    if (attrs["@_w:after"]) {
      const twips = parseFloat(attrs["@_w:after"]);
      if (!Number.isNaN(twips)) spaceAfterPt = Math.min(24, twips / 20);
    }
  }

  // Collect all runs (including inside w:hyperlink, w:ins, w:smartTag)
  const rawRuns: TextRun[] = [];
  const collectRuns = (nodes: OrderedNode[]) => {
    for (const child of nodes) {
      if ("w:r" in child) {
        rawRuns.push(...parseRun(child));
      } else if ("w:hyperlink" in child) {
        collectRuns(getChildren(child, "w:hyperlink"));
      } else if ("w:ins" in child) {
        collectRuns(getChildren(child, "w:ins"));
      } else if ("w:smartTag" in child) {
        collectRuns(getChildren(child, "w:smartTag"));
      } else if ("w:sdt" in child) {
        const sdtContent = findChild(getChildren(child, "w:sdt"), "w:sdtContent");
        if (sdtContent) collectRuns(getChildren(sdtContent, "w:sdtContent"));
      }
    }
  };
  collectRuns(children);

  // Split if there are inline page breaks
  const output: DocBlock[] = [];
  if (pageBreakBefore) {
    output.push({ kind: "page-break", id: `pb-before-${index}` });
    state.isCoverPage = false;
  }

  let currentRuns: TextRun[] = [];
  let segmentIdx = 0;

  const commitParagraph = (runs: TextRun[], hasPageBreakBefore: boolean) => {
    const plainText = runs
      .map((r) => (r.isLineBreak ? " " : r.text))
      .join("")
      .replace(/\s+/g, " ")
      .trim();

    if (!plainText) return;

    const headingLevel = detectHeadingLevel(styleId, runs, plainText);

    // Detect References / Bibliography section start
    if (
      /^(references|bibliography|works cited|reference list|appendix|appendices)\b/i.test(
        plainText
      ) &&
      plainText.split(/\s+/).length <= 5
    ) {
      state.inReferences = true;
    }

    // Detect if main document body has started (e.g., "1. Introduction" or long paragraph)
    const words = plainText.split(/\s+/).filter(Boolean);
    if (
      state.isCoverPage &&
      (words.length >= 45 ||
        /^(1\.?\s+introduction|section\s+1|abstract|executive\s+summary)/i.test(plainText))
    ) {
      state.isCoverPage = false;
    }

    // Determine Turnitin qualifying prose eligibility
    const isTableCaption = /^(table|figure|fig\.?|source|note)\s*\d*[:.\s]/i.test(plainText);
    const qualifyingForAI =
      !state.inReferences &&
      !state.isCoverPage &&
      headingLevel === 0 &&
      !isListItem &&
      !isTableCaption &&
      words.length >= 12;

    output.push({
      kind: "paragraph",
      id: `p-${index}-${segmentIdx++}`,
      runs,
      plainText,
      styleId,
      headingLevel,
      align,
      isListItem,
      listLevel,
      pageBreakBefore: hasPageBreakBefore,
      spaceBeforePt,
      spaceAfterPt,
      inReferences: state.inReferences,
      isCoverPage: state.isCoverPage,
      qualifyingForAI,
    });
  };

  for (const run of rawRuns) {
    if (run.isPageBreak) {
      commitParagraph(currentRuns, false);
      currentRuns = [];
      output.push({ kind: "page-break", id: `pb-inline-${index}-${segmentIdx++}` });
      state.isCoverPage = false;
    } else {
      currentRuns.push(run);
    }
  }
  commitParagraph(currentRuns, false);

  return output;
}

function parseTable(tblNode: OrderedNode, index: number, isCoverPage: boolean): TableBlock | null {
  const children = getChildren(tblNode, "w:tbl");
  const trNodes = findAllChildren(children, "w:tr");
  if (trNodes.length === 0) return null;

  const rows: TableCell[][] = [];
  for (let rIdx = 0; rIdx < trNodes.length; rIdx++) {
    const trChildren = getChildren(trNodes[rIdx], "w:tr");
    const tcNodes = findAllChildren(trChildren, "w:tc");
    const rowCells: TableCell[] = [];

    for (const tc of tcNodes) {
      const tcChildren = getChildren(tc, "w:tc");
      const tcPr = findChild(tcChildren, "w:tcPr");
      const tcPrChildren = tcPr ? getChildren(tcPr, "w:tcPr") : [];
      const shdNode = findChild(tcPrChildren, "w:shd");
      let shadingHex: string | undefined;
      if (shdNode) {
        const fill = getAttrs(shdNode)["@_w:fill"];
        if (fill && /^[0-9A-Fa-f]{6}$/.test(fill) && fill.toUpperCase() !== "FFFFFF") {
          shadingHex = fill.toUpperCase();
        }
      }

      const pNodes = findAllChildren(tcChildren, "w:p");
      const parts: string[] = [];
      let anyBold = false;
      let align: TableCell["align"] = "left";

      for (const pn of pNodes) {
        const pChildren = getChildren(pn, "w:p");
        const pPr = findChild(pChildren, "w:pPr");
        if (pPr) {
          const jc = findChild(getChildren(pPr, "w:pPr"), "w:jc");
          const val = jc ? (getAttrs(jc)["@_w:val"] || "").toLowerCase() : "";
          if (val === "center") align = "center";
          else if (val === "right") align = "right";
        }
        const rNodes = findAllChildren(pChildren, "w:r");
        let lineTxt = "";
        for (const rn of rNodes) {
          const parsedRuns = parseRun(rn);
          for (const pr of parsedRuns) {
            if (pr.bold && pr.text.trim()) anyBold = true;
            lineTxt += pr.text;
          }
        }
        if (lineTxt.trim()) parts.push(lineTxt.trim());
      }

      rowCells.push({
        text: parts.join(" "),
        bold: anyBold || rIdx === 0,
        align,
        shadingHex,
      });
    }
    if (rowCells.length > 0) rows.push(rowCells);
  }

  if (rows.length === 0) return null;

  return {
    kind: "table",
    id: `tbl-${index}`,
    rows,
    hasHeaderRow: rows.length > 1 && rows[0].every((c) => c.bold || Boolean(c.shadingHex)),
    isCoverPage,
  };
}

async function extractHeaderOrFooter(zip: JSZip, prefix: "header" | "footer"): Promise<string> {
  const candidates = Object.keys(zip.files)
    .filter((f) => new RegExp(`^word/${prefix}\\d*\\.xml$`, "i").test(f))
    .sort();
  for (const name of candidates) {
    try {
      const xml = await zip.files[name].async("string");
      const parsed = xmlParser.parse(xml) as OrderedNode[];
      const text = extractRawText(parsed)
        .replace(/PAGE|NUMPAGES/g, "")
        .replace(/\s+/g, " ")
        .trim();
      if (text.length > 2) return text;
    } catch {
      // ignore malformed optional header/footer
    }
  }
  return "";
}

export async function parseDocxBuffer(buffer: Buffer): Promise<ParsedDocx> {
  const zip = await JSZip.loadAsync(buffer);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("Invalid .docx file: missing word/document.xml");
  }

  const docXml = await docFile.async("string");
  const parsed = xmlParser.parse(docXml) as OrderedNode[];
  const docNode = findChild(parsed, "w:document");
  if (!docNode) {
    throw new Error("Invalid .docx XML structure: missing w:document");
  }

  const bodyNode = findChild(getChildren(docNode, "w:document"), "w:body");
  if (!bodyNode) {
    throw new Error("Invalid .docx XML structure: missing w:body");
  }

  const bodyChildren = getChildren(bodyNode, "w:body");

  // Heuristic: does the document appear to have a cover page (a page break within the first 15 nodes)?
  const hasEarlyPageBreak = bodyChildren.slice(0, 18).some((node) => {
    const raw = JSON.stringify(node);
    return raw.includes('"page"') || raw.includes("w:pageBreakBefore");
  });

  const state = {
    inReferences: false,
    isCoverPage: hasEarlyPageBreak,
  };

  const blocks: DocBlock[] = [];
  let idx = 0;

  const processBodyNodes = (nodes: OrderedNode[]) => {
    for (const node of nodes) {
      if ("w:p" in node) {
        blocks.push(...parseParagraph(node, idx++, state));
      } else if ("w:tbl" in node) {
        const tbl = parseTable(node, idx++, state.isCoverPage);
        if (tbl) blocks.push(tbl);
      } else if ("w:sdt" in node) {
        const sdtContent = findChild(getChildren(node, "w:sdt"), "w:sdtContent");
        if (sdtContent) {
          processBodyNodes(getChildren(sdtContent, "w:sdtContent"));
        }
      }
    }
  };
  processBodyNodes(bodyChildren);

  const runningHeader = await extractHeaderOrFooter(zip, "header");
  const runningFooter = await extractHeaderOrFooter(zip, "footer");

  // Calculate accurate Word & Character counts
  let fullText = "";
  let inferredTitle = "";
  for (const b of blocks) {
    if (b.kind === "paragraph") {
      if (!inferredTitle && b.plainText.length >= 3 && b.plainText.length <= 90) {
        inferredTitle = b.plainText;
      }
      fullText += b.plainText + " ";
    } else if (b.kind === "table") {
      for (const row of b.rows) {
        for (const cell of row) {
          fullText += cell.text + " ";
        }
      }
    }
  }

  const normalized = fullText.replace(/\s+/g, " ").trim();
  const words = normalized ? normalized.split(/\s+/) : [];
  const wordCount = words.length;
  const characterCount = normalized.length;

  return {
    blocks,
    runningHeader,
    runningFooter,
    wordCount,
    characterCount,
    inferredTitle: inferredTitle || "Submission",
  };
}
