# pptx-forge

Client-side PowerPoint (`.pptx`) merger built with Next.js, TypeScript, and a dedicated Web Worker. Combines decks exported from different tools (PowerPoint, Google Slides, Canva, Gamma, and `python-pptx`) without triggering desktop PowerPoint repair dialogs or losing themes, media, and speaker notes.

![PPTX Forge Workspace](public/preview.png)

## What It Fixes

- **Per-deck theme isolation (or unification):** Clones each deck's `slideMaster`, `slideLayout`, and `theme` parts into isolated namespaces (`d0_`, `d1_`, ...) so mixed decks retain their original styling, or optionally remaps all slides onto the first deck's master.
- **Strict OOXML schema compliance:** Reassigns colliding `sldId`, `sldLayoutId`, and `sldMasterId` values, enforces a single global `notesMaster` (`maxOccurs="1"`) when multiple decks include speaker notes, rewrites `notesSlide` back-references, and strips orphaned comment relationships.
- **Prefix-agnostic & path-safe parsing:** Handles `ns0:`/`ns1:` XML namespace prefixes (`ElementTree` / `python-pptx` exports) and normalizes leading-slash relationship targets (e.g., `/ppt/slides/slide2.xml`).
- **Aspect ratio normalization:** Scales coordinates, tables (`<a:tbl>`), and nested grouped shapes (`<p:grpSp>`) proportionally across `16:9` and `4:3` decks.
- **Media pipeline:**
  - Deduplicates identical binary assets across decks using SHA-256 hashing.
  - Detects disguised WebP/AVIF streams via magic bytes and transcodes them to PNG via `OffscreenCanvas`.
  - Preserves native `.svg` parts for `<asvg:svgBlip>` vector graphics.
  - Downloads and embeds external `r:link` web images locally so desktop PowerPoint renders them immediately even in Protected View.
  - Flags broken AI-exporter placeholder images via pixel-level canvas analysis and lets you replace them with verified photos or local uploads before exporting.

![PPTX Forge Placeholder Auto-Heal](public/preview-images.png)
- **Font auditing & bulk remapping:** Detects non-system web fonts across loaded decks and remaps them to Windows-safe fonts (`Calibri`, `Times New Roman`, `Arial`, etc.).
- **Charts & internal links:** Clones native PowerPoint charts (`<c:chart>` + embedded `.xlsx` workbooks) and remaps internal slide-to-slide jump hyperlinks to their new output slide numbers.

## Privacy Model

- **Zero file uploads:** All `.pptx` reading, XML graph cloning, media deduplication, and ZIP packaging happen locally inside a browser Web Worker (`src/workers/merge.worker.ts`).
- **Post-export memory wipe:** Enabled by default. After the merged `.pptx` downloads, the app clears stored `ArrayBuffer`s, revokes `blob:` URLs, and restarts the Web Worker to drop the file heap immediately.
- **Optional network calls:** Only `/api/proxy-image` (CORS proxy for external `r:link` images) and `/api/resolve-image` (keyword photo search for broken placeholders) make outbound requests when needed.

## Architecture

    src/
    ├── app/
    │   ├── api/
    │   │   ├── proxy-image/route.ts    # CORS proxy for external r:link images
    │   │   └── resolve-image/route.ts  # Spell-checked photo lookup for broken placeholders
    │   ├── layout.tsx
    │   └── page.tsx                    # 3-pane workspace + worker lifecycle & memory wipe
    ├── components/
    │   ├── DeckSidebar.tsx             # Loaded deck library & slide picker
    │   ├── Dropzone.tsx                # Multi-file .pptx upload
    │   ├── SlideBoard.tsx              # Drag-and-drop slide sorter (@dnd-kit)
    │   ├── MediaReplacer.tsx           # Placeholder inspector, thumbnail picker & upload
    │   ├── FontRemapper.tsx            # Cross-deck font audit & bulk replacement
    │   └── ExportBar.tsx               # Canvas size, theme mode, switches & export report
    ├── engine/
    │   ├── ooxml.ts                    # Prefix-agnostic XML & .rels helpers
    │   ├── inspector.ts                # Deck/slide parser, font audit & media discovery
    │   ├── graphCloner.ts              # Recursive OPC relationship graph cloner
    │   ├── media.ts                    # SHA-256 dedupe, magic-byte check & transcoding
    │   ├── scaler.ts                   # 4:3 <-> 16:9 coordinate, table & group scaler
    │   ├── contentTypes.ts             # [Content_Types].xml builder
    │   ├── validator.ts                # Post-merge structural OOXML validator
    │   └── merger.ts                   # Top-level merge orchestrator
    └── workers/
        └── merge.worker.ts             # Web Worker bridge + OffscreenCanvas pixel classifier

## Local Development

    npm install
    npm run dev

Open `http://localhost:3000`.

## Testing & Verification

    npx tsc --noEmit
    npx vitest run
    npm run build

