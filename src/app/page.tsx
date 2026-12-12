"use client";

import React, { useCallback, useEffect, useRef, useState } from "react";
import {
  Upload,
  FileText,
  Download,
  RefreshCw,
  SlidersHorizontal,
  Check,
  Copy,
  AlertCircle,
  Sparkles,
  ExternalLink,
  X,
} from "lucide-react";

interface ReportStats {
  score: number;
  headline: string;
  submissionId: string;
  totalPages: number;
  docPages: number;
  words: number;
  characters: number;
  highlightedWords: number;
  qualifyingWords: number;
  filename: string;
}

const TZ_OPTIONS = [
  { label: "GMT+5 (Pakistan / PKT)", value: "5" },
  { label: "GMT+0 (UTC / London)", value: "0" },
  { label: "GMT+8 (Malaysia / Singapore)", value: "8" },
  { label: "GMT+10 (Sydney / AEST)", value: "10" },
  { label: "GMT+4 (Dubai / GST)", value: "4" },
  { label: "GMT-5 (New York / EST)", value: "-5" },
  { label: "GMT-8 (Los Angeles / PST)", value: "-8" },
];

export default function HomePage() {
  const [file, setFile] = useState<File | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  // Report configuration
  const [aiMode, setAiMode] = useState<"random" | "custom">("random");
  const [targetPercent, setTargetPercent] = useState<number>(49);
  const [suppressLowScore, setSuppressLowScore] = useState<boolean>(true);

  const [submitterName, setSubmitterName] = useState("Abdullah Zain");
  const [submissionTitle, setSubmissionTitle] = useState("Bs");
  const [assignmentName, setAssignmentName] = useState("Quick Submit");
  const [className, setClassName] = useState("Quick Submit");
  const [institutionName, setInstitutionName] = useState(
    "COMSATS Institute of Information Technology"
  );
  const [submissionId, setSubmissionId] = useState("");
  const [tzOffset, setTzOffset] = useState("5");
  const [showAdvanced, setShowAdvanced] = useState(true);

  // Generation state
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [pdfUrl, setPdfUrl] = useState<string | null>(null);
  const [stats, setStats] = useState<ReportStats | null>(null);
  const [copiedId, setCopiedId] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    return () => {
      if (pdfUrl) URL.revokeObjectURL(pdfUrl);
    };
  }, [pdfUrl]);

  const handleFileSelect = useCallback((selected: File | null) => {
    if (!selected) return;
    if (!selected.name.toLowerCase().endsWith(".docx")) {
      setError("Please upload a valid Microsoft Word (.docx) file.");
      return;
    }
    setError(null);
    setFile(selected);
  }, []);

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const dropped = e.dataTransfer.files?.[0];
    if (dropped) handleFileSelect(dropped);
  };

  const generateReport = async (overrideMode?: "random" | "custom") => {
    if (!file) {
      setError("Please upload a .docx file first.");
      return;
    }

    setLoading(true);
    setError(null);

    try {
      const formData = new FormData();
      formData.append("file", file);
      formData.append("aiMode", overrideMode || aiMode);
      formData.append("targetPercent", String(targetPercent));
      formData.append("suppressLowScore", String(suppressLowScore));
      formData.append("submitterName", submitterName);
      formData.append("submissionTitle", submissionTitle);
      formData.append("assignmentName", assignmentName);
      formData.append("className", className);
      formData.append("institutionName", institutionName);
      if (submissionId.trim()) {
        formData.append("submissionId", submissionId.trim());
      }
      formData.append("tzOffset", tzOffset);

      const res = await fetch("/api/generate", {
        method: "POST",
        body: formData,
      });

      if (!res.ok) {
        const errData = await res.json().catch(() => ({}));
        throw new Error(errData.error || `Server error (${res.status})`);
      }

      const blob = await res.blob();
      const nextUrl = URL.createObjectURL(blob);

      setPdfUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return nextUrl;
      });

      setStats({
        score: parseInt(res.headers.get("X-Turnitin-Score") || "0", 10),
        headline: res.headers.get("X-Turnitin-Headline") || "0%",
        submissionId: res.headers.get("X-Turnitin-Submission-Id") || "",
        totalPages: parseInt(res.headers.get("X-Turnitin-Total-Pages") || "0", 10),
        docPages: parseInt(res.headers.get("X-Turnitin-Doc-Pages") || "0", 10),
        words: parseInt(res.headers.get("X-Turnitin-Words") || "0", 10),
        characters: parseInt(res.headers.get("X-Turnitin-Characters") || "0", 10),
        highlightedWords: parseInt(
          res.headers.get("X-Turnitin-Highlighted-Words") || "0",
          10
        ),
        qualifyingWords: parseInt(
          res.headers.get("X-Turnitin-Qualifying-Words") || "0",
          10
        ),
        filename: res.headers.get("X-Turnitin-Filename") || "AI_Writing_Report.pdf",
      });
    } catch (err) {
      setError(err instanceof Error ? err.message : "Failed to generate report.");
    } finally {
      setLoading(false);
    }
  };

  const handleDownload = () => {
    if (!pdfUrl || !stats) return;
    const a = document.createElement("a");
    a.href = pdfUrl;
    a.download = stats.filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
  };

  const handleCopyId = () => {
    if (!stats?.submissionId) return;
    navigator.clipboard.writeText(stats.submissionId);
    setCopiedId(true);
    setTimeout(() => setCopiedId(false), 1800);
  };

  return (
    <div className="min-h-screen flex flex-col">
      {/* Turnitin Top Bar */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-3 sm:px-6 min-h-16 py-2 sm:py-0 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 sm:gap-4 min-w-0">
            {/* Genuine Turnitin Logo extracted from report */}
            <img
              src="/assets/turnitin-logo.png"
              alt="turnitin"
              className="h-6 sm:h-7 w-auto select-none shrink-0"
            />
            <div className="h-5 w-px bg-slate-200 hidden sm:block" />
            <span className="text-sm font-medium text-slate-600 hidden sm:inline">
              AI Writing Detection — Quick Submit
            </span>
          </div>
          <div className="flex items-center gap-2 text-[10px] sm:text-xs text-slate-500 shrink-0">
            <span className="text-right leading-tight">
              Developed by <span className="font-semibold text-slate-700">Abdullah Zain</span>
            </span>
            <span className="hidden lg:inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-[#e8f4fa] text-[#005a8d] font-medium">
              <span className="w-2 h-2 rounded-full bg-[#0094d8]" />
              2026 Report Format
            </span>
          </div>
        </div>
      </header>

      <div className="bg-[#e8f4fa] border-b border-[#cce5f3]">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-2 text-center text-sm font-semibold text-[#005a8d]">
          Original Turnitin AI Report for Free
        </div>
      </div>

      {/* Main Content */}
      <main className="flex-1 max-w-7xl w-full mx-auto px-3 sm:px-6 py-4 sm:py-6 grid grid-cols-1 lg:grid-cols-12 gap-4 sm:gap-6">
        {/* Left Column: Upload & Settings */}
        <section className="lg:col-span-5 space-y-5">
          {/* Upload Card */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-xs p-5">
            <div className="flex items-center justify-between mb-3">
              <h1 className="text-base font-semibold text-slate-900 font-display">
                Upload Word Submission
              </h1>
              <span className="text-xs text-slate-400 font-medium">.DOCX up to 15 MB</span>
            </div>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`cursor-pointer rounded-lg border-2 border-dashed p-6 text-center transition-all ${
                isDragging
                  ? "border-[#0094d8] bg-[#eef7fc]"
                  : file
                    ? "border-[#6fc9d4] bg-[#f4fbfc]"
                    : "border-slate-300 hover:border-[#0070b8] hover:bg-slate-50"
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                className="hidden"
                onChange={(e) => handleFileSelect(e.target.files?.[0] || null)}
              />

              {file ? (
                <div className="flex items-center justify-between gap-3 text-left">
                  <div className="flex items-center gap-3 min-w-0">
                    <div className="w-10 h-10 rounded-lg bg-[#d5e7f7] text-[#005a8d] flex items-center justify-center shrink-0">
                      <FileText className="w-5 h-5" />
                    </div>
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-slate-900 truncate">
                        {file.name}
                      </p>
                      <p className="text-xs text-slate-500">
                        {(file.size / 1024).toFixed(1)} KB • Ready to scan
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      setFile(null);
                      if (fileInputRef.current) fileInputRef.current.value = "";
                    }}
                    className="p-1.5 rounded-md text-slate-400 hover:text-slate-700 hover:bg-white"
                    title="Remove file"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              ) : (
                <div className="space-y-2">
                  <div className="w-11 h-11 rounded-full bg-[#eef6fb] text-[#0070b8] mx-auto flex items-center justify-center">
                    <Upload className="w-5 h-5" />
                  </div>
                  <p className="text-sm font-medium text-slate-800">
                    Drop your <span className="text-[#0070b8] font-semibold">.docx</span> file here, or click to browse
                  </p>
                  <p className="text-xs text-slate-500">
                    Preserves headings, paragraphs, tables, and references with exact Turnitin PDF formatting
                  </p>
                </div>
              )}
            </div>

            {error && (
              <div className="mt-3 flex items-start gap-2 rounded-lg bg-red-50 border border-red-200 px-3 py-2.5 text-xs text-red-700">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                <span>{error}</span>
              </div>
            )}

            {/* AI Detection Mode */}
            <div className="mt-5 pt-4 border-t border-slate-100 space-y-3">
              <label className="text-xs font-semibold uppercase tracking-wide text-slate-500 block">
                AI Detection Score Mode
              </label>
              <div className="grid grid-cols-2 gap-2">
                <button
                  type="button"
                  onClick={() => setAiMode("random")}
                  className={`px-3 py-2.5 rounded-lg border text-xs font-semibold flex items-center justify-center gap-1.5 transition ${
                    aiMode === "random"
                      ? "border-[#0070b8] bg-[#eef7fc] text-[#005a8d]"
                      : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                  }`}
                >
                  <Sparkles className="w-3.5 h-3.5" />
                  Random Score
                </button>
                <button
                  type="button"
                  onClick={() => setAiMode("custom")}
                  className={`px-3 py-2.5 rounded-lg border text-xs font-semibold flex items-center justify-center gap-1.5 transition ${
                    aiMode === "custom"
                      ? "border-[#0070b8] bg-[#eef7fc] text-[#005a8d]"
                      : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                  }`}
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  Custom Target %
                </button>
              </div>

              {aiMode === "custom" && (
                <div className="rounded-lg bg-slate-50 border border-slate-200 p-3.5 space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-medium text-slate-600">
                      Target AI Percentage
                    </span>
                    <span className="text-sm font-bold text-[#005a8d] font-display">
                      {suppressLowScore && targetPercent > 0 && targetPercent < 20
                        ? `*% (${targetPercent}%)`
                        : `${targetPercent}%`}
                    </span>
                  </div>
                  <input
                    type="range"
                    min={0}
                    max={100}
                    value={targetPercent}
                    onChange={(e) => setTargetPercent(parseInt(e.target.value, 10))}
                    className="w-full accent-[#0070b8]"
                  />
                  <div className="flex flex-wrap gap-1.5">
                    {[0, 24, 49, 68, 85, 100].map((preset) => (
                      <button
                        key={preset}
                        type="button"
                        onClick={() => setTargetPercent(preset)}
                        className={`px-2 py-0.5 rounded text-[11px] font-medium border transition ${
                          targetPercent === preset
                            ? "bg-[#0070b8] text-white border-[#0070b8]"
                            : "bg-white text-slate-600 border-slate-200 hover:border-slate-300"
                        }`}
                      >
                        {preset === 0 ? "0% Clean" : `${preset}%`}
                      </button>
                    ))}
                  </div>
                </div>
              )}

              <label className="flex items-center gap-2 text-xs text-slate-600 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={suppressLowScore}
                  onChange={(e) => setSuppressLowScore(e.target.checked)}
                  className="rounded border-slate-300 accent-[#0070b8]"
                />
                Apply Turnitin &lt;20% asterisk rule (displays <code className="font-semibold">*%</code> with no highlights)
              </label>
            </div>

            {/* Submit Button */}
            <button
              type="button"
              disabled={!file || loading}
              onClick={() => generateReport()}
              className="mt-5 w-full py-3 px-4 rounded-lg bg-[#0070b8] hover:bg-[#005a94] disabled:bg-slate-300 disabled:cursor-not-allowed text-white font-semibold text-sm flex items-center justify-center gap-2 shadow-xs transition cursor-pointer"
            >
              {loading ? (
                <>
                  <RefreshCw className="w-4 h-4 animate-spin" />
                  Generating Turnitin AI Report PDF...
                </>
              ) : (
                <>
                  <FileText className="w-4 h-4" />
                  Generate Turnitin AI Report
                </>
              )}
            </button>
          </div>

          {/* Cover Page Metadata Settings */}
          <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
            <button
              type="button"
              onClick={() => setShowAdvanced((v) => !v)}
              className="w-full px-5 py-3.5 flex items-center justify-between text-left hover:bg-slate-50 transition"
            >
              <span className="text-sm font-semibold text-slate-800">
                Cover Page &amp; Report Details
              </span>
              <span className="text-xs text-[#0070b8] font-medium">
                {showAdvanced ? "Hide" : "Edit"}
              </span>
            </button>

            {showAdvanced && (
              <div className="px-5 pb-5 pt-1 border-t border-slate-100 grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Submitter Name
                  </label>
                  <input
                    type="text"
                    value={submitterName}
                    onChange={(e) => setSubmitterName(e.target.value)}
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Submission Title
                  </label>
                  <input
                    type="text"
                    value={submissionTitle}
                    onChange={(e) => setSubmissionTitle(e.target.value)}
                    placeholder="Auto from file if blank"
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Assignment Name
                  </label>
                  <input
                    type="text"
                    value={assignmentName}
                    onChange={(e) => setAssignmentName(e.target.value)}
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Class Name
                  </label>
                  <input
                    type="text"
                    value={className}
                    onChange={(e) => setClassName(e.target.value)}
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Institution
                  </label>
                  <input
                    type="text"
                    value={institutionName}
                    onChange={(e) => setInstitutionName(e.target.value)}
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Timezone
                  </label>
                  <select
                    value={tzOffset}
                    onChange={(e) => setTzOffset(e.target.value)}
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 bg-white focus:outline-none focus:border-[#0070b8]"
                  >
                    {TZ_OPTIONS.map((tz) => (
                      <option key={tz.value} value={tz.value}>
                        {tz.label}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                    Submission ID (optional)
                  </label>
                  <input
                    type="text"
                    value={submissionId}
                    onChange={(e) => setSubmissionId(e.target.value)}
                    placeholder="Auto: trn:oid:::4674:..."
                    className="w-full px-3 py-2 text-xs rounded-md border border-slate-200 focus:outline-none focus:border-[#0070b8]"
                  />
                </div>
              </div>
            )}
          </div>
        </section>

        {/* Right Column: Live Turnitin PDF Preview & Summary */}
        <section className="lg:col-span-7 flex flex-col gap-4">
          {stats && pdfUrl ? (
            <>
              {/* Score & Actions Banner */}
              <div className="bg-white rounded-xl border border-slate-200 shadow-xs p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                <div className="flex items-center gap-3.5">
                  <div className="w-12 h-12 rounded-xl bg-[#a6e1eb] flex flex-col items-center justify-center shrink-0">
                    <span className="text-base font-bold text-[#191919] leading-none font-display">
                      {stats.headline}
                    </span>
                    <span className="text-[10px] font-semibold text-[#191919]/80 mt-0.5">
                      AI
                    </span>
                  </div>
                  <div>
                    <div className="flex items-center gap-2 flex-wrap">
                      <h2 className="text-base font-semibold text-slate-900 font-display">
                        {stats.headline} detected as AI
                      </h2>
                      <button
                        type="button"
                        onClick={handleCopyId}
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-100 hover:bg-slate-200 text-[11px] text-slate-600 font-mono transition"
                        title="Copy Submission ID"
                      >
                        {stats.submissionId}
                        {copiedId ? (
                          <Check className="w-3 h-3 text-emerald-600" />
                        ) : (
                          <Copy className="w-3 h-3" />
                        )}
                      </button>
                    </div>
                    <p className="text-xs text-slate-500 mt-0.5">
                      {stats.totalPages} PDF Pages ({stats.docPages} Doc Pages) •{" "}
                      {stats.words.toLocaleString()} Words •{" "}
                      {stats.characters.toLocaleString()} Characters
                    </p>
                  </div>
                </div>

                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    disabled={loading}
                    onClick={() => generateReport("random")}
                    className="px-3 py-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-semibold text-slate-700 inline-flex items-center gap-1.5 transition cursor-pointer"
                    title="Re-randomize AI percentage and highlighted passages"
                  >
                    <RefreshCw className={`w-3.5 h-3.5 ${loading ? "animate-spin" : ""}`} />
                    Re-Roll
                  </button>
                  <a
                    href={pdfUrl}
                    target="_blank"
                    rel="noreferrer"
                    className="p-2 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-600 transition"
                    title="Open PDF in new tab"
                  >
                    <ExternalLink className="w-4 h-4" />
                  </a>
                  <button
                    type="button"
                    onClick={handleDownload}
                    className="px-3.5 py-2 rounded-lg bg-[#0070b8] hover:bg-[#005a94] text-white text-xs font-semibold inline-flex items-center gap-1.5 shadow-xs transition cursor-pointer"
                  >
                    <Download className="w-3.5 h-3.5" />
                    Download PDF
                  </button>
                </div>
              </div>

              {/* Embedded Live PDF Viewer */}
              <div className="bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden flex-1 min-h-[720px] flex flex-col">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-xs text-slate-500">
                  <span className="font-medium text-slate-700 truncate">
                    {stats.filename}
                  </span>
                  <span>
                    Highlighted {stats.highlightedWords.toLocaleString()} /{" "}
                    {stats.qualifyingWords.toLocaleString()} qualifying words
                  </span>
                </div>
                <iframe
                  src={`${pdfUrl}#toolbar=1&navpanes=0&view=FitH`}
                  title="Turnitin AI Report PDF Preview"
                  className="w-full flex-1 min-h-[480px] sm:min-h-[680px] border-0"
                />
              </div>
            </>
          ) : (
            <div className="bg-white rounded-xl border border-slate-200 shadow-xs flex-1 min-h-[560px] flex flex-col items-center justify-center p-8 text-center">
              <div className="w-16 h-16 rounded-2xl bg-[#eef7fc] flex items-center justify-center mb-4">
                <FileText className="w-8 h-8 text-[#0070b8]" />
              </div>
              <h2 className="text-lg font-semibold text-slate-900 font-display">
                No AI Report Generated Yet
              </h2>
              <p className="text-sm text-slate-500 max-w-md mt-1.5">
                Upload any <span className="font-medium text-slate-700">.docx</span> Word file on the left and click{" "}
                <span className="font-medium text-slate-700">Generate Turnitin AI Report</span> to preview and download the exact 2026 Turnitin PDF replica.
              </p>

              {/* Spec badges */}
              <div className="mt-6 grid grid-cols-1 sm:grid-cols-3 gap-3 max-w-lg w-full text-left">
                <div className="p-3 rounded-lg bg-slate-50 border border-slate-100">
                  <p className="text-xs font-semibold text-slate-800">Page 1: Cover Page</p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Lexend Deca headings, authentic icons, metadata &amp; stats box
                  </p>
                </div>
                <div className="p-3 rounded-lg bg-slate-50 border border-slate-100">
                  <p className="text-xs font-semibold text-slate-800">Page 2: Overview</p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    2026 consolidated score, blue Caution card, vector AI icon &amp; disclaimer
                  </p>
                </div>
                <div className="p-3 rounded-lg bg-slate-50 border border-slate-100">
                  <p className="text-xs font-semibold text-slate-800">Pages 3+: Highlights</p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Exact <span className="px-1 rounded bg-[#a6e1eb] text-[#191919] font-medium">#A6E1EB</span> pill highlights on contiguous prose passages
                  </p>
                </div>
              </div>
            </div>
          )}
        </section>
      </main>
      <footer className="border-t border-slate-200 bg-white">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 text-center text-xs text-slate-500">
          Developed by Abdullah Zain
        </div>
      </footer>
    </div>
  );
}
