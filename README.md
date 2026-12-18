# Microsoft Word Reverse Engineering

A structured systems-engineering and clean-room reverse-engineering project exploring the internal architecture, data structures, OOXML file format, and paginated layout engine of **Microsoft Word**.

---

## Project Phases

1. **Phase 1 — System Design & C4 Blueprint (`Complete`)**
   Full C4 architecture models (Context, Containers, Components, Code), storage/buffer algorithms, style inheritance cascade, OPC/OOXML internals, Line Services + Page & Table Services (PTS) layout pipelines, and revision/co-authoring architecture.
2. **Phase 2 — `.docx` Reverse-Engineering Lab (`Next`)**
   Build a `.docx` package & XML differential dissector to inspect real Microsoft Word output (`document.xml`, `styles.xml`, `numbering.xml`, `settings.xml` compatibility flags).
3. **Phase 3 — Golden-Master Layout Probing**
   Generate minimal Word test cases, export PDFs, extract exact glyph `(x, y)` coordinates, and validate layout edge cases.
4. **Phase 4 — Clean-Room Engine Prototype**
   Implement a modern local-first Word-compatible core (reusing HarfBuzz, ICU, and Skia for commodity shaping/rendering layers).

---

## Architecture Documentation

Start here: **[docs/architecture/README.md](./docs/architecture/README.md)**

| Document | Focus |
| :--- | :--- |
| [01-c4-architecture.md](./docs/architecture/01-c4-architecture.md) | Full C4 Models (Levels 1–4) and detailed Level 3 component breakdowns |
| [02-data-structures-and-storage.md](./docs/architecture/02-data-structures-and-storage.md) | Piece Tree algorithm, buffer comparison (`< 1,000` pages), flat CP stream tradeoffs, 8-layer Style Cascade, and OOXML/OPC deep dive |
| [03-layout-and-rendering-engine.md](./docs/architecture/03-layout-and-rendering-engine.md) | Keystroke-to-pixel sequence, Line Services + PTS feedback loops, incremental background repagination, Twips/EMUs, and BiDi hit-testing |
| [04-editing-undo-revisions-and-coauthoring.md](./docs/architecture/04-editing-undo-revisions-and-coauthoring.md) | Atomic transactions & Undo/Redo, Track Changes view projections, real-time co-authoring OT sync, and unified Screen/PDF/Accessibility output |
