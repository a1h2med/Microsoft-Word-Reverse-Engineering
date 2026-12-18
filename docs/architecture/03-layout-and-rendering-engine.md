# 03 — Paginated Layout Engine, Feedback Loops & Rendering Pipeline

The **layout engine** is what separates a simple rich-text editor from Microsoft Word. Web browsers lay out an infinitely tall vertical canvas; Word solves **2D paginated flow with coupled constraints** (pages, columns, tables, floating objects, footnotes, and running headers) at 60 FPS.

---

## 1. End-to-End Keystroke-to-Pixel Sequence Diagram

This traces exactly what happens inside Word in the `< 16 ms` budget after the user presses a single key (e.g., typing `"a"` on Page 42 of a 300-page document).

```mermaid
sequenceDiagram
    actor User
    participant UI as UI Shell & IME
    participant Cmd as Command Engine
    participant Doc as Document Model
    participant Sched as Repagination Scheduler
    participant LS as Line Services
    participant PTS as Page & Table Services
    participant Rend as Renderer & GPU

    User->>UI: KeyDown "a"
    UI->>Cmd: Dispatch InsertTextCmd(cp, "a")
    Cmd->>Doc: BeginTransaction()
    Doc->>Doc: PieceTree.insert(cp, "a") in AddBuffer
    Doc->>Doc: Update CHP/PAP interval offsets
    Doc->>Cmd: CommitTransaction -> push to UndoStack
    Doc->>Sched: MarkDirty(cp..cp+1, Paragraph #412)

    Sched->>PTS: LayoutDirtyUpToViewport(Page 42..43)
    PTS->>LS: BreakParagraph(Para #412, availWidthTwips)
    LS->>LS: BiDi + HarfBuzz/DirectWrite Shaping + Hyphenation + Justify
    LS-->>PTS: New LineBoxes for Para #412

    alt Paragraph height unchanged
        PTS->>PTS: Fast path - patch LineBoxes on Page 42 only
    else Paragraph grew by 1 line
        PTS->>PTS: Reflow Page 42 -> push overflow to Page 43
        PTS->>Sched: Enqueue Pages 44..300 for idle background repagination
    end

    PTS-->>Rend: Publish immutable PageBox snapshot for Pages 42..43
    Rend->>Rend: Rasterize dirty tile + draw Caret & Selection overlays
    Rend-->>User: Present frame on screen (< 16ms)
```

---

## 2. Inside the Layout Engine: Line Services (LS) + Page & Table Services (PTS)

Microsoft divides layout into two clean layers:
1. **Line Services (LS)**: Given a paragraph's logical text, computed styles, tab stops, and an available horizontal width (which may be narrowed by floating images!), produce shaped, bidi-ordered, hyphenated, justified **LineBoxes**.
2. **Page & Table Services (PTS)**: Places LineBoxes, Tables, Floating Objects, Footnotes, Columns, and Headers/Footers onto fixed-size **PageBoxes** while enforcing pagination constraints.

### Layout Pipeline & The Famous Feedback Loops

```mermaid
flowchart TD
    Start["Dirty Paragraph / Section Entry"] --> SectionGeom["Resolve Section Geometry\nPage size, margins, header/footer,\ncolumn count & gutter widths"]

    SectionGeom --> AnchorCheck["Check Anchored Floating Objects\nImages / Textboxes anchored here"]
    AnchorCheck --> Exclusion["Compute Horizontal Exclusion Rects\nSquare, Tight polygon, Top/Bottom wrap"]

    Exclusion --> LineBreak["Line Services LS\n1. Itemize scripts & BiDi UAX #9\n2. Shape glyphs OpenType / kerning\n3. Line break UAX #14 + hyphenation\n4. Tab stops & justification"]

    LineBreak --> FootnoteCheck{"Does line contain\nFootnote reference?"}
    FootnoteCheck -- "Yes" --> ReserveFN["Reserve space at page bottom\nShrink remaining body height"]
    FootnoteCheck -- "No" --> FitCheck

    ReserveFN --> Oscillation{"Did shrinking page\npush THIS line off page?"}
    Oscillation -- "Yes - Cycle Detected!" --> CycleBreak["Cycle Breaker Rule\nSplit footnote to next page\nor keep reference line + min footnote"]
    Oscillation -- "No" --> FitCheck

    CycleBreak --> FitCheck{"Does block fit\nin remaining height?"}

    FitCheck -- "Yes" --> ConstraintCheck{"Pagination Constraints\nWidow/Orphan, KeepLinesTogether,\nKeepWithNext, Table RepeatHeader"}
    FitCheck -- "No" --> PageBreak["Break Page / Column\nCarry overflow + repeat Table Header"]

    ConstraintCheck -- "Violated" --> PullBack["Pull lines/paragraph back\nto start of next page/column"]
    ConstraintCheck -- "Satisfied" --> CommitBox["Commit LineBox / TableRowBox\nto current PageBox"]

    PullBack --> PageBreak
    PageBreak --> NextPage["Create / Reuse Next PageBox"]
    NextPage --> AnchorCheck

    CommitBox --> MoreContent{"More dirty content\nin viewport?"}
    MoreContent -- "Yes" --> AnchorCheck
    MoreContent -- "No" --> Fields["Evaluate Page-Dependent Fields\nPAGE, NUMPAGES, STYLEREF"]
    Fields --> Done["Publish Immutable PageBox to Cache"]
```

### The 4 Hardest Pagination Edge Cases in Word

1. **Footnote Oscillation (Fixed-Point Cycle):** Line 40 on Page 1 contains Footnote #5 (3 lines tall). Reserving 3 lines at the bottom shrinks the body to 39 lines, pushing Line 40 to Page 2. Removing Line 40 frees those 3 lines, so Line 40 fits on Page 1 again! Word breaks this cycle deterministically by splitting the footnote across pages or forcing a controlled break.
2. **`keepWithNext` Chains:** Headings have `keepWithNext=true` so a heading is never stranded at the bottom of a page. If a user accidentally puts `keepWithNext=true` on 80 consecutive paragraphs (longer than 1 full page), PTS must detect that the chain exceeds page height and break it rather than looping infinitely.
3. **Table Splitting & AutoFit:** A table with `AutoFit to Contents` requires a **two-pass measurement** (compute min/max natural width of every cell across all rows, resolve column grid widths, then lay out rows and split tall rows across page boundaries while cloning `tblHeader` rows at the top of each continuation page).
4. **Anchored Floating Objects (`Wrap Square / Tight`):** A floating image anchored to Paragraph 5 can displace Paragraph 4 or Paragraph 6, which can move Paragraph 5 to the next page—pulling its own anchor along with it! PTS enforces strict monotonic placement rules (`layoutInCell`, `allowOverlap`, `verticalRelativeTo`) to guarantee convergence.

---

## 3. Incremental Background Repagination State Machine

Word never blocks typing to repaginate a 500-page thesis. Instead, it runs an **incremental state machine**:

```mermaid
stateDiagram-v2
    [*] --> Clean

    Clean --> DirtyViewport : User edit / style change / window resize
    DirtyViewport --> VisibleSynced : Synchronous layout of dirty range up to viewport bottom (< 16ms)

    VisibleSynced --> BackgroundRepaginating : Idle timer tick (e.g. 5ms slice)
    BackgroundRepaginating --> BackgroundRepaginating : Layout next N pages (stop if page boundary converges!)
    BackgroundRepaginating --> DirtyViewport : New user keystroke interrupts idle slice
    BackgroundRepaginating --> Clean : Reached end of doc OR page break synced with cached page

    VisibleSynced --> DirtyViewport : User scrolls down into unpaginated pages
```

### The "Pagination Convergence" Optimization
Suppose you insert 2 words on Page 5 of a 500-page book, and Page 5 still ends at the exact same paragraph/CP as before (or Page 6 absorbs the extra line cleanly without spilling into Page 7). The moment `Page[k].endCp == CachedPage[k].endCp` (and no running footnotes/floats/section numbering changed), **background repagination terminates immediately**—Pages 7 through 500 don't need to be touched at all!

---

## 4. Coordinate Systems & BiDi Hit-Testing Pipeline

### Exact Coordinate Hierarchy

```mermaid
flowchart LR
    Screen["Screen Space\nDevice Pixels px\nAffected by DPI & Zoom %"]
    Canvas["Scroll Canvas Space\nVirtual Logical Pixels\nStacked Pages + Page Gaps"]
    Page["Page Local Space\nInteger Twips 1/1440 in\nOrigin = Top-Left of paper"]
    Content["Content / Column Space\nTwips relative to margins\n& column x-offset"]
    Line["LineBox Local Space\nBaseline-relative Twips\nAscent above, Descent below"]
    Glyph["GlyphRun & Cluster\nVisual x -> Logical CP\nvia BiDi + Shaping cluster map"]

    Screen <-->|"÷ (DPI/96 × Zoom)"| Canvas
    Canvas <-->|"Subtract PageRect(x,y)\n× 15 Twips/px"| Page
    Page <-->|"Subtract Margins\n& Column Offset"| Content
    Content <-->|"Binary search LineBox y"| Line
    Line <-->|"Binary search Glyph x\n-> cpClusters[i]"| Glyph
```

### Why Hit-Testing Needs Cluster Maps & Caret Affinity
- **Ligatures & Complex Scripts (e.g., Arabic, `fi` ligature, Emoji ZWJ):** One glyph can map to 2–7 UTF-16 code units, or 1 Unicode character can decompose into multiple glyphs. HarfBuzz/DirectWrite provides a `cluster` array mapping each glyph back to its logical `CP`.
- **BiDi (Mixed English + Arabic on the same line):** Visual left-to-right `x` coordinates do **not** increase monotonically with logical `CP`! Each `GlyphRun` stores its `bidiLevel` (even = LTR, odd = RTL) so clicking and arrow-key navigation move smoothly in visual order while selection highlights correctly in logical `CP` order.
- **Line-Wrap Caret Affinity (`Leading` vs. `Trailing`):** At a soft line wrap, the **same logical CP** exists at the end of Line 1 *and* the start of Line 2! Word tracks a 1-bit `CaretAffinity` flag so clicking the end of Line 1 keeps the blinking caret at the end of Line 1 rather than jumping down to the start of Line 2.
