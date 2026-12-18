# 01 — C4 Architecture Models of Microsoft Word

This document presents the complete **C4 Model** (Context → Containers → Components → Code) for Microsoft Word's desktop and shared-core architecture.

---

## C4 Level 1: System Context Diagram

Shows how Microsoft Word interacts with the user, the host operating system, local/cloud storage, collaboration backends, and third-party extensibility platforms.

```mermaid
flowchart TB
    User["Author / Reviewer\n(Person)\nCreates, edits, formats, reviews,\nand prints paginated documents"]

    Word["Microsoft Word\n(Software System)\nWYSIWYG paginated word processor\nwith OOXML fidelity and co-authoring"]

    OS["Host Operating System\n(Windows / macOS / Web)\nWindowing, GPU, IME, System Fonts,\nClipboard, Printing, Accessibility UIA"]

    FileSys["Local File System\n(External Storage)\n.docx, .doc, .rtf, .pdf, .dotx templates"]

    Cloud["OneDrive / SharePoint & Fluid Relay\n(External Cloud System)\nDocument storage, version history,\nand real-time co-authoring sync"]

    Addins["Add-ins & Automation Ecosystem\n(External Extensions)\nCOM / VBA macros and Office.js web add-ins"]

    Proofing["Cloud & Local Proofing Services\n(External Service)\nEditor grammar, spell check,\nhyphenation, translation, Copilot"]

    User -->|"Types, formats, reviews,\nprints documents"| Word
    Word -->|"Renders frames, queries fonts,\nreads IME, exposes A11y tree"| OS
    Word -->|"Reads/writes OOXML packages\nand exports PDF/XPS"| FileSys
    Word <-->|"Syncs edit operations, presence,\nand version snapshots"| Cloud
    Word <-->|"Exposes Document Object Model APIs"| Addins
    Word <-->|"Sends text spans, receives\ndiagnostics & suggestions"| Proofing
```

---

## C4 Level 2: Container Diagram

Zooming inside **Microsoft Word**, the system decomposes into 8 major runtime containers. In modern Microsoft Office, containers 3 through 7 live largely inside the shared cross-platform **C++ Core (`mso` + `wwlib`)**, while container 1 is platform-native (Win32/NetUI on Windows, Cocoa on macOS, React/Fluent on Web).

```mermaid
flowchart TB
    User["User Input & Display"]

    subgraph WordSystem["Microsoft Word Application"]
        UI["1. UI Shell & Chrome\nC++ Win32 NetUI / Cocoa / React\nRibbon, status bar, rulers, panes,\nIME handling, mouse/keyboard routing"]

        Cmd["2. Editing & Command Engine\nC++\nInput dispatch, transactions, Undo/Redo,\nclipboard, find/replace, field evaluation"]

        DocModel["3. Core Document Engine\nC++\nPiece Table text buffer, CP stream,\nproperty runs, style cascade, revisions"]

        Layout["4. Paginated Layout Engine\nC++ Line Services + PTS\nLine breaking, shaping, pagination,\ntables, floats, footnotes, columns"]

        Render["5. Display List & Renderer\nC++ Direct2D / CoreGraphics / Skia\nPage tiling, glyph painting, selection,\ncaret, squiggles, zoom & scroll"]

        FileIO["6. File I/O & Converters\nC++\nOOXML .docx ZIP/XML, legacy .doc OLE2,\nRTF, HTML, PDF/Print exporter"]

        Services["7. Background Services\nC++ Worker Threads\nSpell/grammar proofing, autosave,\nword count, outline & accessibility tree"]

        Sync["8. Co-Authoring Sync Engine\nC++ / HTTP & WebSockets\nOp transform / CRDT merge, FSSHTTP,\npresence cursors, conflict resolution"]
    end

    User <--> UI
    UI -->|"Commands & viewport events"| Cmd
    UI <-->|"Hit-testing & paint requests"| Render
    Cmd -->|"Mutates text & properties"| DocModel
    Cmd -->|"Emits local ops"| Sync
    Sync -->|"Applies remote ops"| DocModel
    DocModel -->|"Invalidation ranges dirty CPs"| Layout
    DocModel <-->|"Reads spans for proofing/A11y"| Services
    DocModel <-->|"Serialize / deserialize"| FileIO
    Layout -->|"Produces immutable Page Display Lists"| Render
    Layout -->|"Provides exact page geometry"| FileIO
    Services -->|"Decoration overlays squiggles"| Render
```

---

## C4 Level 3: Component Diagrams

Level 3 zooms inside the **three core runtime containers** that make Microsoft Word unique: the **Core Document Engine (3A)**, the **Paginated Layout Engine (3B)**, and the **Display List & Renderer (3C)**. Each component below has one narrow responsibility so that the system can run **selectively** (only invoking the components touched by a given user action or headless pipeline).

### 3A. Core Document Engine (Storage & Formatting)

```mermaid
flowchart LR
    subgraph DocEngine["Core Document Engine Container"]
        API["Document Facade & Cursor API\nLogical CP addressing and range queries"]
        PT["Piece Tree Buffer\nOriginal read-only buffer + append-only\nadd buffer + balanced piece index"]
        Sentinels["Structural Index\nFast lookup for Paragraph marks,\nTable cells, Sections, and Fields"]
        PropStore["Property Run Tables\nInterval trees for CHP, PAP,\nSEP, TAP, and sprm deltas"]
        Styles["Style & Numbering Resolver\nResolves Normal -> Heading -> Table\n-> Direct formatting & list counters"]
        RevStore["Revision & Annotation Store\nTrack Changes inserts/deletes,\nBookmarks, Comments, Content Controls"]
        DirtyMgr["Invalidation Tracker\nMaps edited CP ranges to\ndirty layout invalidation events"]
    end

    API --> PT
    API --> Sentinels
    API --> PropStore
    API --> RevStore
    PropStore --> Styles
    PT --> DirtyMgr
    PropStore --> DirtyMgr
    RevStore --> DirtyMgr
```

#### Component-by-Component Breakdown (3A)

| Component | Exact Responsibility | Why It Exists Separately |
| :--- | :--- | :--- |
| **Document Facade & Cursor API** | Single entry point for reading/mutating the document via logical Character Positions (`CP`) and ranges (`[startCp, endCp]`). | Keeps callers (UI, Commands, File I/O, Layout) decoupled from internal buffer representation—you can swap a Piece Tree for a Rope without changing upper layers. |
| **Piece Tree Buffer** | Stores the raw character sequence across an immutable `Original` buffer and an append-only `Add` buffer indexed by a balanced tree. | Guarantees fast `O(log P)` edits anywhere in a large document and cheap Undo/Redo without shifting megabytes of text. |
| **Structural Index** | Maintains fast lookup tables/markers for structural sentinels: paragraph marks (`¶`), table cell/row boundaries, section breaks, and field delimiters. | Lets Layout and Navigation jump directly to "Paragraph #412" or "Table #3, Row #2" in `O(log N)` instead of scanning raw characters linearly. |
| **Property Run Tables** | Stores sparse formatting deltas (`sprm` / XML property bags) mapped to CP intervals for Characters (`CHP`), Paragraphs (`PAP`), Sections (`SEP`), and Tables (`TAP`). | Avoids duplicating font/color/spacing structs on every character—only formatting *boundaries* consume memory. |
| **Style & Numbering Resolver** | Evaluates the 8-layer style inheritance chain (`docDefaults → Normal → Heading 1 → Table Style → Direct`) and computes dynamic list counters (`1.1`, `1.2`, `a)`). | Separates *stored formatting deltas* from *resolved effective formatting*, allowing style-level edits (e.g., changing `Heading 1` color) to propagate instantly without rewriting runs. |
| **Revision & Annotation Store** | Tracks non-destructive overlays: Track Changes (`ins`/`del`/`fmt`), Comments, Bookmarks, and Content Controls keyed to CP ranges. | Annotations frequently cross paragraph/table boundaries and can be filtered out depending on view mode (`Final` vs. `All Markup`) without altering the core text buffer. |
| **Invalidation Tracker** | Listens to mutations from Piece Tree, Property Store, and Revisions, coalescing them into minimal `DirtyRange(startCp, endCp)` events. | Prevents full-document re-layout; tells the Paginated Layout Engine the exact paragraph/page where reflow must start. |

### 3B. Paginated Layout Engine (Line Services + Page & Table Services)

```mermaid
flowchart TB
    subgraph LayoutEngine["Paginated Layout Engine Container"]
        Scheduler["Incremental Repagination Scheduler\nPrioritizes visible viewport first,\ndefers downstream pages to idle ticks"]

        LS["Line Services - LS\nUnicode BiDi, OpenType shaping,\nhyphenation, tab stops, justification"]

        PTS["Page & Table Services - PTS\nFlow controller for pages, columns,\nparagraphs, widow/orphan, keep-with-next"]

        TableSolver["Table Layout Solver\nAutoFit grid sizing, cell merging,\nrow splitting, repeating header rows"]

        FloatMgr["Floating Object & Wrap Manager\nAnchor resolution, exclusion polygons\nSquare, Tight, Through, Top/Bottom"]

        FootnoteMgr["Footnote & Endnote Negotiator\nBottom-of-page space reservation\nand oscillation cycle-breaker"]

        HeaderMgr["Header / Footer & Field Evaluator\nEvaluates PAGE, NUMPAGES, STYLEREF\nonce page numbers stabilize"]

        PageCache["Versioned Page Box Cache\nStores positioned PageBox -> ColumnBox\n-> LineBox -> GlyphRun trees"]
    end

    Scheduler --> PTS
    PTS <--> LS
    PTS <--> TableSolver
    PTS <--> FloatMgr
    PTS <--> FootnoteMgr
    PTS --> HeaderMgr
    PTS --> PageCache
    HeaderMgr --> PageCache
```

#### Component-by-Component Breakdown (3B)

| Component | Exact Responsibility | Why It Exists Separately |
| :--- | :--- | :--- |
| **Incremental Repagination Scheduler** | Budgets CPU time per frame: lays out dirty content up to the visible viewport synchronously (`< 16 ms`) and schedules remaining pages in idle slices. | Keeps typing silky-smooth on 500+ page documents and halts early the moment downstream page breaks converge with cached pages. |
| **Line Services (LS)** | Converts one logical paragraph + available line widths into shaped, BiDi-reordered, hyphenated, tab-aligned, justified `LineBox`es. | Isolates ultra-complex international typography (Arabic, Indic, CJK, OpenType ligatures, kerning) from page/column flow math. |
| **Page & Table Services (PTS)** | Orchestrates vertical flow across columns and pages, enforcing `widowControl`, `keepLinesTogether`, and `keepWithNext` rules. | Acts as the master constraint solver deciding *what fits on Page N* and *what overflows to Page N+1*. |
| **Table Layout Solver** | Runs two-pass column width negotiation (`AutoFit`), resolves horizontal/vertical cell spans, splits tall rows across pages, and clones `tblHeader` rows. | Tables have 2D grid constraints that violate simple top-to-bottom paragraph flow—every cell is itself a mini-document! |
| **Floating Object & Wrap Manager** | Resolves where anchored images/textboxes land on the page and computes horizontal exclusion zones (`Square`, `Tight`, `Through`, `Top/Bottom`) that narrow Line Services' available width. | Decouples geometric polygon/rectangle wrapping math from line breaking so LS only asks *"what horizontal intervals are free at vertical coordinate `y`?"*. |
| **Footnote & Endnote Negotiator** | Reserves space at the bottom of a page as footnote references appear in body text, and executes deterministic cycle-breaking when adding a footnote pushes its own reference off the page. | Footnotes create a circular layout dependency (body height ↔ footnote height) that requires specialized fixed-point / split logic. |
| **Header / Footer & Field Evaluator** | Evaluates page-dependent fields (`PAGE`, `NUMPAGES`, `STYLEREF`) and lays out section headers/footers once page boundaries stabilize. | Headers/footers cannot be finalized until PTS knows the page number and which headings landed on that page. |
| **Versioned Page Box Cache** | Stores immutable, integer-positioned (`Twips`/`EMUs`) layout trees (`PageBox → ColumnBox → LineBox → GlyphRun`) keyed by document version. | Allows the Renderer, Hit-Tester, PDF Exporter, and Background Services to read consistent page geometry without blocking or re-running layout. |

### 3C. Rendering, Hit-Testing & Output Pipeline

```mermaid
flowchart LR
    PageCache["Versioned Page Box Cache"]

    subgraph RenderContainer["Display List & Renderer Container"]
        Viewport["Viewport & Zoom Manager\nMaps scroll offset + DPI scale\nto visible page rectangles"]
        TileCache["GPU Tile & Glyph Atlas Cache\nCaches rasterized subpixel glyphs\nand page surface tiles"]
        Painter["Display List Painter\nDraws page shadow, borders, shading,\nimages, shapes, and glyph runs"]
        Overlay["Interactive Overlay Painter\nSelection rects, blinking caret,\nspell squiggles, track-change bars"]
        HitTest["BiDi Hit-Test Engine\nScreen x,y -> Page -> LineBox\n-> Visual Glyph -> Logical CP"]
    end

    GPU["OS GPU / 2D Canvas\nDirect2D / Skia / Metal"]
    PDF["PDF / Print Backend\nSame Display List -> Vector PDF"]

    PageCache --> Viewport
    PageCache --> HitTest
    Viewport --> Painter
    Painter --> TileCache
    TileCache --> GPU
    Overlay --> GPU
    PageCache --> PDF
```

#### Component-by-Component Breakdown (3C)

| Component | Exact Responsibility | Why It Exists Separately |
| :--- | :--- | :--- |
| **Viewport & Zoom Manager** | Culls the document down to only the 1–3 pages currently visible in the window and computes the `Twips ↔ Device Pixels` transform for the current zoom and monitor DPI. | Scrolling and zooming happen entirely here—zero calls to the Document or Layout Engines! |
| **GPU Tile & Glyph Atlas Cache** | Caches rasterized font glyphs (in a GPU texture atlas) and rendered page tiles in an LRU cache, evicting off-screen pages to keep VRAM/RAM bounded. | Ensures 60–120 FPS scrolling and prevents memory explosion on large image-heavy documents. |
| **Display List Painter** | Walks the visible `PageBox` display list and issues vector/text/image draw calls in strict z-order (page background → behind-text floats → shading/borders → text glyphs → in-front-of-text floats). | Pure stateless projection from `PageBox` to draw commands—making screen rendering and vector PDF export share identical visual rules. |
| **Interactive Overlay Painter** | Draws transient UI decorations *above* the cached page tiles: blinking caret, selection highlight polygons, remote co-author cursors, spell/grammar squiggles, and track-change margin bars. | Moving the cursor or blinking the caret never invalidates or re-rasterizes the expensive underlying page tile! |
| **BiDi Hit-Test Engine** | Performs the inverse transform of painting: maps a mouse click `(screenX, screenY)` → `PageBox` → `LineBox` → `GlyphRun` → `(logical CP, caretAffinity)` using shaping cluster maps and BiDi levels. | Guarantees accurate click/drag selection across mixed LTR/RTL text, ligatures, multi-column layouts, and nested table cells. |

---

## C4 Level 4: Code / Class Architecture Diagram

This class diagram shows the exact core types and relationships needed to implement Word's document, formatting, layout, and transaction model cleanly.

```mermaid
classDiagram
    class Document {
        +PieceTree textBuffer
        +PropertyStore properties
        +StyleSheet styles
        +NumberingCatalog numbering
        +SectionList sections
        +RevisionStore revisions
        +UndoManager undoManager
        +insertText(cp, text, chp)
        +deleteRange(startCp, endCp)
        +applyProperty(range, sprm)
        +resolveFormat(cp) ComputedFormat
    }

    class PieceTree {
        +Buffer originalBuffer
        +AppendBuffer addBuffer
        +PieceNode root
        +uint64 totalLength
        +insert(cp, utf16Str)
        +delete(cp, length)
        +slice(startCp, endCp) string
    }

    class PieceNode {
        +BufferKind source
        +uint64 offset
        +uint64 length
        +uint64 leftSubtreeLen
        +uint32 paragraphCount
        +PieceNode left
        +PieceNode right
    }

    class PropertyStore {
        +IntervalTree chpRuns
        +IntervalTree papRuns
        +IntervalTree sepRuns
        +IntervalTree tapRuns
        +getDirectChp(cp) SprmList
        +getDirectPap(paraCp) SprmList
    }

    class StyleSheet {
        +Map~StyleId, StyleDef~ styles
        +StyleDef docDefaults
        +resolveStyleChain(styleId) ComputedFormat
    }

    class ComputedFormat {
        +string fontFamily
        +int32 fontSizeHalfPt
        +bool bold
        +bool italic
        +uint32 colorRgba
        +Alignment align
        +int32 spaceBeforeTwips
        +int32 spaceAfterTwips
        +LineSpacingRule lineRule
    }

    class LayoutEngine {
        +Document doc
        +PageCache pages
        +DirtyRangeQueue dirtyQueue
        +layoutUpToViewport(scrollY)
        +stepBackgroundRepagination(budgetMs)
        +hitTest(pageIdx, xTwips, yTwips) CaretPos
    }

    class PageBox {
        +uint32 pageNumber
        +int32 widthTwips
        +int32 heightTwips
        +uint64 startCp
        +uint64 endCp
        +List~ColumnBox~ columns
        +List~FloatBox~ floats
        +List~FootnoteBox~ footnotes
    }

    class LineBox {
        +int32 xTwips
        +int32 yTwips
        +int32 widthTwips
        +int32 ascentTwips
        +int32 descentTwips
        +uint64 startCp
        +uint64 endCp
        +List~GlyphRun~ runs
    }

    class GlyphRun {
        +FontId font
        +int32 sizeTwips
        +int32 xOffsetTwips
        +uint8 bidiLevel
        +List~uint16~ glyphIds
        +List~int32~ advancesTwips
        +List~uint32~ cpClusters
    }

    class Transaction {
        +TransactionId id
        +List~EditOp~ forwardOps
        +List~EditOp~ inverseOps
        +SelectionState beforeSelection
        +SelectionState afterSelection
    }

    Document *-- PieceTree
    PieceTree *-- PieceNode
    Document *-- PropertyStore
    Document *-- StyleSheet
    Document *-- Transaction
    PropertyStore ..> ComputedFormat : computes with StyleSheet
    StyleSheet ..> ComputedFormat
    LayoutEngine --> Document : reads
    LayoutEngine *-- PageBox
    PageBox *-- LineBox
    LineBox *-- GlyphRun
```

---

## Key Architectural Takeaway

Notice the **unidirectional data flow** at the heart of Word:

1. **Commands** mutate only the **Document Model** (`PieceTree` + `PropertyStore`) inside atomic **Transactions**.
2. The Document Model emits **CP Invalidation Ranges** (e.g., `"CP 14,200..14,215 modified"`).
3. The **Layout Engine** recomputes affected **PageBoxes / LineBoxes** lazily from the top of the dirty range downward.
4. The **Renderer**, **Hit-Tester**, **PDF Exporter**, and **Accessibility Tree** all read from the same immutable **PageBox Display List**—guaranteeing 100% WYSIWYG parity between screen and printed PDF.
