# 04 — Editing Commands, Undo/Redo, Track Changes, Co-Authoring & Output Pipelines

Beyond text storage and layout, Microsoft Word is famous for rock-solid **Undo/Redo**, **Track Changes**, **real-time co-authoring**, and **exact print/PDF fidelity**. This document models those four subsystems.

---

## 1. Command Pattern, Atomic Transactions & Undo/Redo Stack

Every user action—whether typing a letter, pasting a 10-row table, or clicking **Replace All** across 200 pages—is wrapped in an atomic **Transaction**.

```mermaid
flowchart LR
    Action["User Action\nTyping / Paste / Format / ReplaceAll"] --> Dispatcher["Command Dispatcher\nValidates selection & locks"]
    Dispatcher --> Tx["Atomic Transaction\nGroup of primitive EditOps:\nInsertText, DeleteText, ApplySprm"]

    Tx --> Coalesce{"Can coalesce with\nprevious Tx?\ne.g. continuous typing\nwithin 1.5s word boundary"}
    Coalesce -- "Yes" --> Merge["Merge into top UndoEntry\nSo Ctrl+Z undoes whole word"]
    Coalesce -- "No" --> Push["Push new UndoEntry\nClear RedoStack"]

    Merge --> Apply["Apply to Document Model\nPieceTree + PropertyStore"]
    Push --> Apply

    Apply --> UndoStack["Undo Stack\nStores inverse ops +\nPiece descriptors +\nBefore/After Selection"]
    UndoStack <-->|"Ctrl+Z / Ctrl+Y"| RedoStack["Redo Stack"]
```

### Why Transactions Matter for Word
- **Composite Operations Are Atomic:** Pasting HTML or running a Macro might execute 500 primitive edits (inserting text, adding styles, creating a numbering instance, inserting images). Wrapping them in one `Transaction` guarantees a single `Ctrl+Z` cleanly reverts *all 500* edits and restores the exact previous selection.
- **Zero-Copy Undo via Piece Tree:** Because the Piece Tree's `Original` and `Add` buffers are never overwritten, undoing a 50-page deletion simply restores the deleted piece descriptors without copying a single byte of text.

---

## 2. Track Changes (Revisions) & View Projection Architecture

Track Changes is **not** a diff computed on save—it is a first-class **non-destructive overlay** stored directly inside the document stream (`<w:ins>`, `<w:del>`, `<w:rPrChange>`, `<w:pPrChange>` in OOXML).

```mermaid
flowchart TB
    subgraph Storage["Underlying Document Stream - All Revisions Preserved"]
        Raw["CP Stream contains BOTH old deleted text AND new inserted text\nTagged with RevisionId -> Author, Timestamp, Kind Ins/Del/Move/Fmt"]
    end

    Mode{"Active Markup View Mode"}

    Raw --> Mode
    Mode -- "No Markup - Final" --> ProjFinal["Hide Deleted spans\nRender Inserted spans normally"]
    Mode -- "Original" --> ProjOrig["Render Deleted spans normally\nHide Inserted spans"]
    Mode -- "All Markup" --> ProjAll["Render Deleted spans as Red Strikethrough\nRender Inserted spans as Red Underline\nRender Margin Revision Bars & Balloons"]
    Mode -- "Simple Markup" --> ProjSimple["Render Final text cleanly +\nShow red vertical change bars in left margin"]

    ProjFinal --> Layout["Paginated Layout Engine\nLayout sees ONLY the projected stream!"]
    ProjOrig --> Layout
    ProjAll --> Layout
    ProjSimple --> Layout
```

### Critical Architectural Insight
Notice that the **Layout Engine does not need special-case deletion logic** when projecting `Final` or `Original` views! A lightweight **Revision Filter / Projection Layer** sits between `Document` and `LayoutEngine`:
- In **No Markup**, deleted ranges are skipped transparently (just like hidden text).
- In **All Markup**, deleted ranges remain visible with strikethrough formatting and margin balloons are added as an extra margin column in PageBox geometry.
- **Accept All Changes** simply strips `<w:del>` pieces permanently and removes `<w:ins>` revision tags; **Reject All Changes** does the exact inverse.

---

## 3. Real-Time Co-Authoring & Sync Architecture

Modern Word supports simultaneous real-time editing across Desktop (C++), Web (TypeScript), and Mobile clients via cloud sync (historically paragraph-locking over **FSSHTTP / Cobalt**, evolving into low-latency operation-based **OT / Fluid-style** co-authoring).

```mermaid
sequenceDiagram
    participant Alice as Alice Client (Local)
    participant SyncA as Alice Sync Engine
    participant Cloud as Co-Authoring Relay / Service
    participant SyncB as Bob Sync Engine
    participant Bob as Bob Client (Remote)

    Note over Alice,Bob: Both start at Document Version v10

    par Concurrent Edits at v10
        Alice->>SyncA: Local Op A: Insert "fast " at CP 6
        SyncA->>Alice: Optimistically apply Op A immediately (0ms latency)
        SyncA->>Cloud: Send Op A (baseVersion=10)
    and
        Bob->>SyncB: Local Op B: Insert "very " at CP 0
        SyncB->>Bob: Optimistically apply Op B immediately (0ms latency)
        SyncB->>Cloud: Send Op B (baseVersion=10)
    end

    Cloud->>Cloud: Serialize order: Op B wins v11, transform Op A against Op B -> Op A' (CP 6+5 = CP 11)
    Cloud-->>SyncB: Ack Op B as v11
    Cloud-->>SyncA: Broadcast Op B (v11) + Ack Op A' as v12
    Cloud-->>SyncB: Broadcast Op A' (v12: Insert "fast " at CP 11)

    SyncA->>Alice: Transform pending/caret against Op B -> apply Op B at CP 0
    SyncB->>Bob: Apply Op A' at CP 11

    Note over Alice,Bob: Both converge identically at v12: "very Hello fast world."
```

### Key Co-Authoring Challenges Specific to Word
1. **Local Undo vs. Global History:** Pressing `Ctrl+Z` on Alice's machine must undo *Alice's* last edit without erasing *Bob's* edits! Alice's Undo stack must transform her stored inverse operations against incoming remote operations from Bob.
2. **Presence & Caret Projection:** Remote users' carets/selections are transmitted as logical `(CP, affinity)` anchors, transformed locally, and painted by the `Interactive Overlay Painter` as colored flags without re-running layout.
3. **Structural Conflicts (Tables / Styles / Lists):** Concurrent edits like Alice merging Table Cells `[0,0..0,1]` while Bob deletes Column 1 require structured tree/table conflict rules beyond plain character OT.

---

## 4. Unified Output Pipeline: Screen, PDF/Print & Accessibility (UIA)

One of Microsoft Word's cleanest architectural wins is that **Screen Rendering**, **Printing / PDF Export**, and **Screen-Reader Accessibility** all consume the **exact same Layout PageBox Display List**.

```mermaid
flowchart LR
    Doc["Document Model\nLogical Text, Styles, Tables, Alt-Text"]
    Layout["Paginated Layout Engine\nProduces Versioned PageBox Display List\nExact integer Twips/EMUs"]

    Screen["Screen Renderer\nDirect2D / Skia GPU Tiles\n+ Caret, Selection, Zoom"]
    PrintPDF["Print & Vector PDF Exporter\nWrites exact Glyph IDs, Embedded Fonts,\nVector Paths, Bookmarks, PDF/UA Tags"]
    A11y["OS Accessibility Tree\nWindows UI Automation UIA / macOS NSAccessibility\nExposes bounding rects, caret, headings, tables"]

    Doc --> Layout
    Doc -->|"Logical semantics\nheadings, alt-text, table headers"| A11y
    Doc -->|"Document outline & tags"| PrintPDF
    Layout --> Screen
    Layout --> PrintPDF
    Layout -->|"Exact visual bounding boxes"| A11y
```

> **Engineering benefit for your clone:** If you build your renderer on **Skia** (or a clean abstract `DrawBackend` interface), implementing **Export to PDF** is almost *free*—Skia ships with a native `SkPDF` backend that consumes the exact same `DrawGlyphRun / DrawRect / DrawImage` commands as your screen canvas!
