import { DocBlock, ParagraphBlock } from "./docx-parser";

export interface SentenceSpan {
  id: string;
  paragraphId: string;
  sentenceIndex: number;
  text: string;
  wordCount: number;
  startChar: number;
  endChar: number;
}

export interface AISelectionResult {
  /** Integer 0..100 used for calculations */
  scorePercent: number;
  /** Exact Turnitin Overview headline value (e.g. "49%", "0%", or "*%") */
  headlineScore: string;
  /** Exact Turnitin AI-generated row prefix (e.g. "49", "0", or "*%") */
  breakdownScore: string;
  /** Set of highlighted sentence IDs (`${paragraphId}::${sentenceIndex}`) */
  highlightedIds: Set<string>;
  /** Map of paragraphId -> segmented sentences */
  sentencesByParagraph: Map<string, SentenceSpan[]>;
  totalQualifyingWords: number;
  highlightedWords: number;
}

const ABBREVIATIONS = new Set([
  "al", "dr", "mr", "mrs", "ms", "prof", "sr", "jr", "vs", "etc", "eg", "ie",
  "fig", "no", "vol", "pp", "ed", "eds", "inc", "ltd", "plc", "corp", "co",
  "st", "u.s", "u.k", "e.g", "i.e", "et",
]);

/**
 * Splits academic prose into sentences while preserving citations like
 * "(Kim et al., 2025)" and abbreviations like "U.S." or "e.g.".
 */
export function splitIntoSentences(paragraphId: string, text: string): SentenceSpan[] {
  const spans: SentenceSpan[] = [];
  const len = text.length;
  let start = 0;
  let idx = 0;
  let parenDepth = 0;

  for (let i = 0; i < len; i++) {
    const ch = text[i];
    if (ch === "(" || ch === "[") parenDepth++;
    else if ((ch === ")" || ch === "]") && parenDepth > 0) parenDepth--;

    const isTerminator = ch === "." || ch === "?" || ch === "!";
    if (!isTerminator || parenDepth > 0) continue;

    // Must be followed by whitespace + uppercase/quote/digit, or end of text
    const next = text[i + 1];
    const afterNext = text[i + 2];
    const atEnd = i === len - 1;
    const followedBySpace = next === " " || next === "\t";
    const looksLikeNewSentence =
      atEnd ||
      (followedBySpace &&
        afterNext !== undefined &&
        /[A-Z0-9"'\u201C\u2018(]/.test(afterNext));

    if (!looksLikeNewSentence) continue;

    // Check abbreviation before period
    if (ch === ".") {
      const before = text.slice(Math.max(0, i - 10), i);
      const lastToken = before.split(/[\s(]+/).pop()?.toLowerCase() || "";
      if (
        ABBREVIATIONS.has(lastToken) ||
        /^[a-z]\.[a-z]$/i.test(lastToken) ||
        (/^\d+$/.test(lastToken) && next !== " ")
      ) {
        continue;
      }
    }

    const slice = text.slice(start, i + 1).trim();
    if (slice.length > 0) {
      const wc = slice.split(/\s+/).filter(Boolean).length;
      spans.push({
        id: `${paragraphId}::${idx}`,
        paragraphId,
        sentenceIndex: idx,
        text: slice,
        wordCount: wc,
        startChar: start,
        endChar: i + 1,
      });
      idx++;
    }
    start = i + 1;
    while (start < len && text[start] === " ") start++;
  }

  if (start < len) {
    const tail = text.slice(start).trim();
    if (tail.length > 0) {
      spans.push({
        id: `${paragraphId}::${idx}`,
        paragraphId,
        sentenceIndex: idx,
        text: tail,
        wordCount: tail.split(/\s+/).filter(Boolean).length,
        startChar: start,
        endChar: len,
      });
    }
  }

  return spans;
}

/** Deterministic-capable PRNG (Mulberry32) so re-rolls always vary cleanly */
function createRng(seed: number): () => number {
  let a = seed >>> 0;
  return function () {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export interface AISelectionOptions {
  mode: "random" | "custom";
  targetPercent?: number; // 0..100 when mode === "custom"
  suppressLowScore?: boolean; // Turnitin <20% -> "*%" rule
  seed?: number;
}

export function selectAIHighlights(
  blocks: DocBlock[],
  options: AISelectionOptions
): AISelectionResult {
  const rng = createRng(
    options.seed ?? Math.floor(Date.now() ^ (Math.random() * 0xffffffff))
  );

  const sentencesByParagraph = new Map<string, SentenceSpan[]>();
  const qualifyingParagraphs: ParagraphBlock[] = [];
  const flatSentences: SentenceSpan[] = [];

  for (const block of blocks) {
    if (block.kind !== "paragraph") continue;
    const segs = splitIntoSentences(block.id, block.plainText);
    sentencesByParagraph.set(block.id, segs);

    if (block.qualifyingForAI && segs.length > 0) {
      qualifyingParagraphs.push(block);
      flatSentences.push(...segs);
    }
  }

  // Fallback if document is very short and had no long qualifying paragraphs
  if (flatSentences.length === 0) {
    for (const block of blocks) {
      if (block.kind !== "paragraph" || block.inReferences || block.headingLevel > 0) continue;
      const segs = sentencesByParagraph.get(block.id) || [];
      if (segs.length > 0 && block.plainText.split(/\s+/).length >= 5) {
        qualifyingParagraphs.push(block);
        flatSentences.push(...segs);
      }
    }
  }

  const totalQualifyingWords = flatSentences.reduce((sum, s) => sum + s.wordCount, 0);

  // Determine target percentage
  let targetPercent: number;
  if (options.mode === "custom" && typeof options.targetPercent === "number") {
    targetPercent = Math.max(0, Math.min(100, Math.round(options.targetPercent)));
  } else {
    // Realistic Turnitin random distribution:
    // 15% chance of 0% clean, 85% chance of 21%..84%
    const roll = rng();
    if (roll < 0.15) {
      targetPercent = 0;
    } else {
      targetPercent = Math.floor(21 + rng() * 64);
    }
  }

  const highlightedIds = new Set<string>();

  if (totalQualifyingWords === 0 || targetPercent === 0) {
    return {
      scorePercent: 0,
      headlineScore: "0%",
      breakdownScore: "0",
      highlightedIds,
      sentencesByParagraph,
      totalQualifyingWords,
      highlightedWords: 0,
    };
  }

  // Turnitin low-score suppression rule: 1-19% displays "*%" and applies no highlights
  if (options.suppressLowScore && targetPercent > 0 && targetPercent < 20) {
    return {
      scorePercent: targetPercent,
      headlineScore: "*%",
      breakdownScore: "*%",
      highlightedIds,
      sentencesByParagraph,
      totalQualifyingWords,
      highlightedWords: 0,
    };
  }

  if (targetPercent >= 100) {
    for (const s of flatSentences) highlightedIds.add(s.id);
    return {
      scorePercent: 100,
      headlineScore: "100%",
      breakdownScore: "100",
      highlightedIds,
      sentencesByParagraph,
      totalQualifyingWords,
      highlightedWords: totalQualifyingWords,
    };
  }

  // Contiguous passage clustering: pick contiguous multi-sentence blocks inside paragraphs
  // (just like Turnitin's sliding-window AI detector highlights full passages, not isolated words)
  const targetWords = Math.round((targetPercent / 100) * totalQualifyingWords);
  let highlightedWords = 0;

  // Shuffle paragraph indices for natural distribution across the document
  const paraIndices = qualifyingParagraphs.map((_, i) => i);
  for (let i = paraIndices.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    [paraIndices[i], paraIndices[j]] = [paraIndices[j], paraIndices[i]];
  }

  // Pass 1: Select contiguous clusters (2 sentences up to full paragraph)
  for (const pIdx of paraIndices) {
    if (highlightedWords >= targetWords) break;
    const para = qualifyingParagraphs[pIdx];
    const segs = sentencesByParagraph.get(para.id) || [];
    if (segs.length === 0) continue;

    const remaining = targetWords - highlightedWords;
    const paraWords = segs.reduce((acc, s) => acc + s.wordCount, 0);

    // 55% chance to take entire paragraph if it fits reasonably
    if (paraWords <= remaining * 1.15 && (segs.length <= 4 || rng() < 0.55)) {
      for (const s of segs) {
        highlightedIds.add(s.id);
        highlightedWords += s.wordCount;
      }
      continue;
    }

    // Otherwise pick a random contiguous span inside the paragraph
    const startIdx = Math.floor(rng() * Math.max(1, segs.length - 1));
    for (let k = startIdx; k < segs.length; k++) {
      const s = segs[k];
      if (highlightedWords + s.wordCount > targetWords + 18 && highlightedWords > 0) {
        break;
      }
      highlightedIds.add(s.id);
      highlightedWords += s.wordCount;
      if (highlightedWords >= targetWords) break;
    }
  }

  // Pass 2: Fine-tune if still noticeably below target
  if (highlightedWords < targetWords - 12) {
    for (const s of flatSentences) {
      if (highlightedIds.has(s.id)) continue;
      if (highlightedWords + s.wordCount <= targetWords + 10) {
        highlightedIds.add(s.id);
        highlightedWords += s.wordCount;
      }
      if (highlightedWords >= targetWords) break;
    }
  }

  const realizedPercent =
    options.mode === "custom"
      ? targetPercent
      : Math.max(1, Math.min(100, Math.round((highlightedWords / totalQualifyingWords) * 100)));

  return {
    scorePercent: realizedPercent,
    headlineScore: `${realizedPercent}%`,
    breakdownScore: `${realizedPercent}`,
    highlightedIds,
    sentencesByParagraph,
    totalQualifyingWords,
    highlightedWords,
  };
}
