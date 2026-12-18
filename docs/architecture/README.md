# Microsoft Word — Complete System Design & Architecture Blueprint

This documentation suite breaks down the internal system design, C4 architecture models, core data structures, layout algorithms, rendering pipelines, and file-format architecture of **Microsoft Word** (combining insights from Word's desktop C++ core, Microsoft Open Specifications `[MS-DOC]` / `[MS-DOCX]` / ECMA-376, and modern Word for the Web).

The goal of this blueprint is to give you a **complete mental model** before starting **Phase 2 (Reverse-Engineering Lab)** so you know *why* Word works the way it does—and *what not to rewrite from scratch*.

---

## Document Index

| Document | Contents & Diagrams |
| :--- | :--- |
| **[01-c4-architecture.md](./01-c4-architecture.md)** | Full **C4 Model**: Level 1 (System Context), Level 2 (Containers), Level 3 (Component breakdowns for Document Engine, Layout Engine, and Renderer), Level 4 (Core Class/Code Diagram) |
| **[02-data-structures-and-storage.md](./02-data-structures-and-storage.md)** | **Piece Table / Piece Tree**, Flat Character Position (CP) Stream & Sentinels, **Style Inheritance Cascade**, **OOXML (`.docx`) Package ER Diagram**, and Legacy `.doc` Binary Mapping |
| **[03-layout-and-rendering-engine.md](./03-layout-and-rendering-engine.md)** | **Keystroke-to-Pixel Sequence Diagram**, **Line Services & Page/Table Services (PTS)**, Footnote/Float Feedback Loops, **Incremental Repagination State Machine**, Coordinate Systems (Twips/EMUs), and BiDi Hit-Testing |
| **[04-editing-undo-revisions-and-coauthoring.md](./04-editing-undo-revisions-and-coauthoring.md)** | **Command & Transaction Undo/Redo**, **Track Changes & Revision Views**, **Real-Time Co-Authoring (OT/CRDT Sync)**, and **PDF/Print/Accessibility Dual-Output Pipeline** |

---

## Core Architectural Principles of Microsoft Word

1. **Flat Character Stream, Not a DOM Tree**
   Unlike browsers (HTML DOM), Word's lowest-level text model is a 1D sequence of Character Positions (`CP`) backed by a **Piece Table**, with formatting stored in parallel interval tables (`CHP`, `PAP`, `SEP`, `TAP`). This allows O(log N) editing on 1,000-page documents and effortless overlapping ranges (comments, bookmarks, spelling squiggles, track changes, bold spans can all cross paragraph boundaries cleanly).
2. **Integer Layout Geometry (Zero Float Drift)**
   Word computes layout in deterministic integer units:
   - **1 Point (pt)** = `20 Twips` (`1/72` inch)
   - **1 Inch** = `1,440 Twips` = `914,400 EMUs` (English Metric Units)
   - **1 Millimeter** = `36,000 EMUs` (exact integer!)
   - **1 Pixel @ 96 DPI** = `15 Twips` = `9,525 EMUs`
3. **Strict Separation of Document Model vs. Paginated Layout vs. Rendering**
   Pages do **not** exist in the document model (except explicit breaks). Pages are a *derived projection* computed lazily by the layout engine from the document stream, current printer/font metrics, and section geometry.
4. **Incremental Lazy Repagination**
   On every keystroke, Word invalidates only the affected paragraph/page range, lays out synchronously up to the bottom of the visible viewport (budget: `< 16 ms` for 60 FPS), and repaginates downstream pages asynchronously during idle ticks.

---

## Smart Engineering Strategy: What to Build vs. What to Reuse

Rewriting 40 years of commodity low-level software is indeed a waste of time. If you build an exact, modern Word-compatible engine, **reuse proven libraries for the commodity layers** and **engineer the true Word core yourself**:

| Subsystem | Reuse Proven Library (Don't Rewrite) | Build Yourself (The Real Word Core) |
| :--- | :--- | :--- |
| **Unicode, BiDi, Line-Break (UAX #9, #14, #29)** | `ICU` or `unicode-bidi` / `icu4x` | — |
| **OpenType Text Shaping & Font Parsing** | **HarfBuzz** + **FreeType** (or DirectWrite on Windows) | — |
| **GPU 2D Vector/Text Rendering & PDF Export** | **Skia** (includes PDF backend!) or **Direct2D** | Display List / Page Cache + Selection & Caret Overlays |
| **ZIP & XML Parsing (`.docx`)** | `zlib`/`minizip` + `pugixml`/`quick-xml` | **OOXML Semantic Loader/Serializer** (mapping XML ↔ internal model) |
| **Document Storage & Formatting** | — | **Piece Tree + Parallel Property Runs + Style Cascade** |
| **Paginated Flow Engine** | — | **Line Breaker + Page & Table Services (PTS) + Float/Footnote Solver** |
| **Editing, Undo/Redo, Track Changes** | — | **Transactional Command Engine + Revision Projection** |

---

## Roadmap: From Architecture to Reverse-Engineering

1. **Phase 1 (Current): System Design & C4 Blueprint** — Complete architecture reference (`01` through `04`).
2. **Phase 2 (Next — Option A): `.docx` Reverse-Engineering Lab** — Build a Python/CLI `.docx` dissector & differential analyzer to inspect real Microsoft Word output (`document.xml`, `styles.xml`, `numbering.xml`, `settings.xml` compatibility flags) and verify our model against Word's actual behavior.
3. **Phase 3: Golden-Master Layout Probing** — Generate micro test documents in Word, export to PDF, extract exact glyph `(x, y)` coordinates, and build an automated visual/coordinate test suite.
4. **Phase 4: Clean-Room Engine Implementation** — Implement the core Piece Tree → OOXML Loader → Style Resolver → Paginated Layout Engine → Skia/Canvas Renderer incrementally against the golden-master tests.
