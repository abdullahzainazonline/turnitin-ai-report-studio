# Turnitin AI Writing Report Studio (Next.js + Vercel)

A complete, zero-external-server Next.js 15 web application that accepts Microsoft Word (`.docx`) uploads and generates an exact **2026 Turnitin AI Writing Report PDF** replica—pixel-matched to Turnitin's Cover Page, Overview Page, header/footer chrome, fonts, colors, vector icons, and pill-capped `#A6E1EB` AI highlights.

## Exact Turnitin Specifications Implemented

- **Page Size:** US Letter (`612 × 792 pt`)
- **Global Chrome (Pages 1..N):** Authentic Turnitin wordmark (`turnitin-logo.png`), `Page {k} of {N} - {Cover Page | Overview | AI Writing Submission}`, and right-aligned `Submission ID   trn:oid:::4674:XXXXXXXXX` in `Noto Sans Regular` `6.03pt` `#242424`.
- **Page 1 (Cover Page):** `Lexend Deca Medium` (`19.97pt` & `16.90pt`, `#191919`), Assignment / Class / Institution icon rows, `Document Details` metadata stack (`Noto Sans SemiBold`, `#636363` / `#111111`), and `#F8F8F8` Pages / Words / Characters summary card.
- **Page 2 (Overview):** `Lexend Deca Medium` `17pt` headline (`{X}% detected as AI`), rounded `#D5E7F7` Caution card (`Caution: Review required.`), vector cyan robot badge (`#6FC9D4` / `#2D2D2D`), consolidated single-category `AI-generated` score row, and verbatim Disclaimer block.
- **Pages 3..N (AI Writing Submission):** Parses `.docx` paragraphs, headings, bold/italic runs, tables, lists, running headers/footers, and page breaks directly in pure TypeScript (`jszip` + `fast-xml-parser`). Randomly highlights contiguous multi-sentence qualifying prose passages (excluding headings, tables, cover pages, and References/Bibliography) using Turnitin's exact `#A6E1EB` (`rgb(0.651, 0.882, 0.922)`) pill-capped highlight bars.

## Run Locally

```bash
npm install
npm run dev
```

Open [http://localhost:3000](http://localhost:3000).

> Note: `npm install` automatically runs `scripts/download-fonts.mjs` to fetch `LexendDeca-Medium.ttf` from Google Fonts into `public/fonts/`. `NotoSans` and `LiberationSans` TTFs + authentic Turnitin PNG assets are already pre-bundled in `public/`.

## Deploy Live to Vercel (2 Minutes)

1. Push this folder to a new GitHub repository.
2. Go to [vercel.com/new](https://vercel.com/new) and import the repository.
3. Click **Deploy** — zero environment variables, Docker containers, or paid APIs required!
