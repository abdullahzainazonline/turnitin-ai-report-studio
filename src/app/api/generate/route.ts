import { NextRequest, NextResponse } from "next/server";
import { parseDocxBuffer } from "@/lib/docx-parser";
import { selectAIHighlights } from "@/lib/ai-selector";
import { generateTurnitinReportPdf, ReportMetadata } from "@/lib/turnitin-pdf";
import {
  formatFileSize,
  formatTurnitinDate,
  generateSubmissionId,
} from "@/lib/formatters";

export const runtime = "nodejs";
export const maxDuration = 30;

export async function POST(req: NextRequest) {
  try {
    const formData = await req.formData();
    const file = formData.get("file");

    if (!file || !(file instanceof File)) {
      return NextResponse.json(
        { error: "Please upload a Microsoft Word (.docx) file." },
        { status: 400 }
      );
    }

    const fileName = file.name || "Document.docx";
    if (!fileName.toLowerCase().endsWith(".docx")) {
      return NextResponse.json(
        { error: "Only .docx Word files are supported." },
        { status: 400 }
      );
    }

    if (file.size > 15 * 1024 * 1024) {
      return NextResponse.json(
        { error: "File exceeds maximum size of 15 MB." },
        { status: 400 }
      );
    }

    const arrayBuffer = await file.arrayBuffer();
    const buffer = Buffer.from(arrayBuffer);

    // 1. Parse .docx structure
    const parsed = await parseDocxBuffer(buffer);

    // 2. Read configuration fields
    const str = (key: string, fallback: string) => {
      const val = formData.get(key);
      return typeof val === "string" && val.trim().length > 0 ? val.trim() : fallback;
    };

    const modeRaw = str("aiMode", "random");
    const mode = modeRaw === "custom" ? "custom" : "random";
    const targetPercentRaw = parseInt(str("targetPercent", "49"), 10);
    const targetPercent = Number.isNaN(targetPercentRaw) ? 49 : targetPercentRaw;
    const suppressLowScore = str("suppressLowScore", "true") === "true";
    const tzOffsetRaw = parseFloat(str("tzOffset", "5"));
    const tzOffset = Number.isNaN(tzOffsetRaw) ? 5 : tzOffsetRaw;

    const nowFormatted = formatTurnitinDate(new Date(), tzOffset);
    const submissionId = str("submissionId", "") || generateSubmissionId();

    const meta: ReportMetadata = {
      submitterName: str("submitterName", "Abdullah Zain"),
      submissionTitle: str("submissionTitle", parsed.inferredTitle.slice(0, 60)),
      assignmentName: str("assignmentName", "Quick Submit"),
      className: str("className", "Quick Submit"),
      institutionName: str(
        "institutionName",
        "COMSATS Institute of Information Technology"
      ),
      submissionId,
      submissionDate: str("submissionDate", nowFormatted),
      downloadDate: str("downloadDate", nowFormatted),
      fileName,
      fileSizeLabel: formatFileSize(file.size),
    };

    // 3. Randomly (or deterministically by target %) select contiguous AI passages
    const aiSelection = selectAIHighlights(parsed.blocks, {
      mode,
      targetPercent,
      suppressLowScore,
    });

    // 4. Generate exact pixel-locked Turnitin AI Writing Report PDF
    const result = await generateTurnitinReportPdf(parsed, aiSelection, meta);

    const outBaseName = fileName.replace(/\.docx$/i, "");
    const safeDownloadName = `${outBaseName.replace(/[^a-zA-Z0-9._-]/g, "_")}_AI_Report.pdf`;

    return new NextResponse(Buffer.from(result.pdfBytes), {
      status: 200,
      headers: {
        "Content-Type": "application/pdf",
        "Content-Disposition": `inline; filename="${safeDownloadName}"`,
        "X-Turnitin-Score": String(result.aiScorePercent),
        "X-Turnitin-Headline": result.headlineScore,
        "X-Turnitin-Submission-Id": meta.submissionId,
        "X-Turnitin-Total-Pages": String(result.totalPages),
        "X-Turnitin-Doc-Pages": String(result.documentPages),
        "X-Turnitin-Words": String(result.wordCount),
        "X-Turnitin-Characters": String(result.characterCount),
        "X-Turnitin-Highlighted-Words": String(result.highlightedWords),
        "X-Turnitin-Qualifying-Words": String(result.totalQualifyingWords),
        "X-Turnitin-Filename": safeDownloadName,
      },
    });
  } catch (err) {
    console.error("[api/generate] Error:", err);
    const message =
      err instanceof Error ? err.message : "Failed to generate AI report PDF.";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
