# 02 — Data Structures, Storage Engine & OOXML Package Architecture

This document details how Microsoft Word stores text, formatting, styles, lists, tables, and files—both in memory and on disk (`.docx` OOXML and legacy `.doc`).

---

## 1. The Piece Table & Piece Tree (Text Storage Engine)

Instead of storing a document as one giant mutable string (which costs `O(N)` memory copy per keystroke) or an array of line strings (which explodes on paste/reflow), Word uses a **Piece Table**—and modern editors upgrade its descriptor list to a **Red-Black / B-Tree Piece Tree** for `O(log P)` lookups (`P` = number of pieces).

### How an Edit Works (Before vs. After Inserting `"fast "` at CP 6)

Suppose the file on disk contains `"Hello world."` and the user types `"fast "` before `"world."`.

```mermaid
flowchart TB
    subgraph Buffers["Immutable & Append-Only Raw Buffers"]
        Orig["Original Buffer - Read Only\nIndex 0..11: Hello world."]
        Add["Add Buffer - Append Only\nIndex 0..4: fast "]
    end

    subgraph Before["Piece Table BEFORE Insert"]
        B1["Piece 0: ORIG offset=0 len=12\nHello world."]
    end

    subgraph After["Piece Table AFTER Insert at CP 6"]
        A1["Piece 0: ORIG offset=0 len=6\nHello "]
        A2["Piece 1: ADD offset=0 len=5\nfast "]
        A3["Piece 2: ORIG offset=6 len=6\nworld."]
        A1 --> A2 --> A3
    end

    B1 -.-> Orig
    A1 -.-> Orig
    A2 -.-> Add
    A3 -.-> Orig
```

### Step-by-Step Walkthrough of the Piece Tree Algorithm

A **Piece Tree** combines a classic **Piece Table** (two raw buffers) with a **balanced binary search tree** (typically a Red-Black Tree or B-Tree) over the piece descriptors.

#### 1. What Each `PieceNode` Stores
Each node in the tree represents one contiguous slice of text from either `ORIG` or `ADD`, plus **subtree summary metadata**:
- `buffer`: `ORIG` (read-only file buffer) or `ADD` (append-only edit buffer)
- `offset`, `length`: exact slice `[offset, offset + length)` inside that buffer
- `leftSubtreeChars`: total characters in the node's entire `left` subtree
- `leftSubtreeParagraphs`: total `\r` (`¶`) marks in the node's entire `left` subtree

#### 2. Lookup: `findNodeAt(targetCp)` — `O(log P)`
Start at `node = root` with `remaining = targetCp`:
1. If `remaining < node.leftSubtreeChars` → descend to `node.left`.
2. Else subtract `node.leftSubtreeChars` from `remaining`:
   - If `remaining < node.length` → **Found!** The character is inside `node` at local offset `node.offset + remaining`.
   - Else subtract `node.length` from `remaining` and descend to `node.right`.

#### 3. Insert: `insert(cp, text)` — `O(log P)`
1. **Append** `text` to the end of `AddBuffer` (at `addPos = addBuffer.len`), recording `newLen = text.len`.
2. **Locate** the piece containing `cp` using `findNodeAt(cp)`.
3. **Fast-path Coalescing (Sequential Typing):** If the cursor is right at the end of the previous piece *and* that piece ends at the tail of `AddBuffer`, simply increment `piece.length += newLen` (zero new nodes created!).
4. **Split Case (Mid-Piece Insert):** Split the found node `[offset, offset + length)` at `localOffset`:
   - Left piece: `[offset, offset + localOffset)`
   - New middle piece: `(ADD, addPos, newLen)`
   - Right piece: `[offset + localOffset, offset + length)`
5. **Rebalance & Bubble Up:** Rebalance the Red-Black/B-Tree and update `leftSubtreeChars` / `leftSubtreeParagraphs` along the ancestor path back to the root (`O(log P)`).

#### 4. Delete: `delete(startCp, deleteLen)` — `O(log P + K)`
1. Find the start piece and end piece covering `[startCp, startCp + deleteLen)`.
2. Trim the right side of the start piece, trim the left side of the end piece, and remove the `K` completely covered pieces in between.
3. **Notice:** No bytes are ever erased from `Original` or `AddBuffer`!

#### 5. Undo/Redo Efficiency & Memory Bounds
- **Why Undo is fast:** Because neither `Original` nor `Add` buffers are ever mutated in place, undoing an edit only swaps back the lightweight Piece descriptors (`~32 bytes` each).
- **Preventing unbounded memory growth:** An append-only `AddBuffer` + `UndoStack` would eventually consume excessive RAM during long sessions with huge pastes/deletions. Production engines solve this with three policies:
  1. **Configurable Undo Cap & Memory Budget** (e.g., user-configurable max undo depth or RAM ceiling).
  2. **Disk Spilling:** Oversized undo payloads (deleted images, massive pastes) spill to a local scratch/temp file on disk, prompting the user if an operation exceeds the configured undo budget.
  3. **Buffer Compaction (GC):** On save (or when unreachable bytes in `AddBuffer` exceed a threshold), compact live pieces into a fresh clean buffer and drop dead history.

### Comparing Text Buffer Algorithms for `< 1,000` Pages (~3 MB of Text)

If your target scope is documents under 1,000 pages (~500,000 words ≈ 3 MB UTF-8), a Piece Tree is not your only option:

| Algorithm | Used By | Local Typing | Random Edit | Cache Locality | Snapshot / Undo Cost | Best Fit |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Gap Buffer** | Emacs | `O(1)` fastest | `O(N)` move gap (~0.3 ms for 3 MB) | Excellent | Must log deleted text | Single-cursor `< 1,000` pages, simplest to code |
| **B-Tree Rope** (512B–4KB leaves) | Zed, Xi-Editor, Ropey | `O(log N)` (depth 2–3!) | `O(log N)` | Excellent | `O(log N)` via Copy-on-Write | Best all-around modern engine (fast + immutable snapshots) |
| **Piece Tree** | VS Code, Word | `O(1)` coalesced | `O(log P)` | Good (degrades if fragmented) | Zero-copy descriptors | Huge multi-100 MB files loaded read-only |
| **B-Tree of Paragraphs** | LibreOffice (`SwNodes`), ProseMirror | `O(1)` inside para | `O(log Para)` | Excellent | Per-paragraph copy | Rich word processors where paragraph boundaries dominate |

---

## 2. Flat Character Position (CP) Stream & Sentinel Characters

Word's document body is modeled as a **single flat 1D array of Character Positions (`CP`)**, plus parallel sub-stories (Headers/Footers, Footnotes, Endnotes, Comments, Textboxes).

```mermaid
flowchart LR
    CP0["CP 0..4\nHello"]
    CP5["CP 5\nSpace"]
    CP6["CP 6..10\nWorld"]
    CP11["CP 11\n0x0D Para Mark ¶\nHolds PAP!"]
    CP12["CP 12..15\nCell1"]
    CP16["CP 16\n0x07 Cell End"]
    CP17["CP 17..20\nCell2"]
    CP21["CP 21\n0x07 Cell End"]
    CP22["CP 22\n0x07 Row End\nHolds TAP!"]
    CP23["CP 23\n0x0C Section Break\nHolds SEP!"]

    CP0 --> CP5 --> CP6 --> CP11 --> CP12 --> CP16 --> CP17 --> CP21 --> CP22 --> CP23
```

### Special Sentinel Characters in Word's Internal Stream

| Character / Code | Meaning | Formatting Attached |
| :--- | :--- | :--- |
| `0x0D` (`\r`, `¶`) | Paragraph terminator | **PAP** (Paragraph Properties: alignment, spacing, indents, list ID, keep-with-next) |
| `0x0B` (`\v`) | Soft line break (`Shift+Enter`) | Keeps same paragraph & PAP, forces new line |
| `0x07` | Table cell end / row end | **TAP** (Table & Row Properties on the row-ending `0x07`) |
| `0x0C` | Page break or Section break | **SEP** (Section Properties: paper size, margins, columns, orientation) |
| `0x01` / `0x08` | Inline / Floating object anchor | Links to DrawingML shape / embedded image metadata |
| `0x13` / `0x14` / `0x15` | Field Begin / Separator / End | Encodes dynamic fields: `{ PAGE }`, `{ TOC }`, `{ REF }`, `{ HYPERLINK }` |
| `0x02` | Footnote / Endnote reference | Anchors a sub-story entry in the Footnote/Endnote CP stream |

> **Why Word uses a flat stream instead of a tree:** Comments, bookmarks, spelling errors, selection ranges, and Track Changes frequently **cross paragraph and table boundaries** (e.g., a comment starting mid-sentence in Paragraph 1 and ending mid-cell in a Table). A 1D CP range `[startCp, endCp]` handles overlapping, non-hierarchical annotations effortlessly!

### Tradeoffs: Major Drawbacks of the Flat CP Stream

While brilliant for overlapping annotations, a pure flat sentinel stream has real engineering drawbacks:
1. **Fragile Structural Invariants (Sentinel Corruption):** Tables (`0x07`), fields (`0x13/14/15`), and paragraphs (`0x0D`) are encoded as magic characters inside the text stream. Deleting one sentinel without its paired partner corrupts document structure, so *every* edit command must enforce strict sentinel-guard validation.
2. **Global Coordinate Shifting:** Inserting 1 character at CP `0` shifts every downstream CP across `chpRuns`, `papRuns`, `sepRuns`, comments, bookmarks, and cached layout pages—forcing all auxiliary stores to use relative-length trees rather than plain absolute offsets.
3. **Awkward Nested Hierarchies:** Operations like deleting a table column, nesting a table inside a cell, or serializing to hierarchical `.docx` XML require reconstructing a tree from flat markers.
4. **The Modern Hybrid Alternative:** Newer editors often combine a **Structured Block Tree** (`Document → Sections → Paragraphs / Tables`) with **1D local offsets inside each block** plus **anchored range markers `(blockId, offset)`** for cross-block comments/selections—keeping strict structural safety while still supporting overlapping spans!

---

## 3. Formatting Model & Style Inheritance Cascade

Word never duplicates every font/spacing field on every character. Instead, formatting is stored as sparse delta lists (**`sprm` — Single Property Modifiers** in binary `.doc`, or XML property bags `<w:rPr>` / `<w:pPr>` in `.docx`) and resolved at layout time through a strict **8-layer cascade**.

```mermaid
flowchart TD
    L1["1. Application Hardcoded Fallbacks\nTimes New Roman / Aptos, 11pt, Left, Single"]
    L2["2. Document Defaults\nstyles.xml -> docDefaults rPrDefault / pPrDefault"]
    L3["3. Base Style Chain\nNormal -> Heading Base -> Heading 1"]
    L4["4. Table Style & Conditional Overrides\nTableGrid -> FirstRow / BandedRow / FirstCol"]
    L5["5. Numbering / List Level Properties\nnumbering.xml -> abstractNum -> lvl pPr / rPr"]
    L6["6. Paragraph Style + Linked Character Style\nw:pStyle and w:rStyle"]
    L7["7. Direct Paragraph Properties PAP\nw:p -> w:pPr on the terminating ¶ mark"]
    L8["8. Direct Character Properties CHP\nw:r -> w:rPr on the individual run"]
    Out["Final ComputedFormat\nCached per Run / Paragraph for Line Services"]

    L1 --> L2 --> L3 --> L4 --> L5 --> L6 --> L7 --> L8 --> Out
```

### Subtle Word Quirks to Remember (Crucial for Reverse-Engineering!)
- **Toggle Properties (`Bold`, `Italic`, `Caps`, `Strike`)**: In Word's style hierarchy, applying a Character Style with `bold=true` on top of a Paragraph Style that is *already* `bold=true` can **XOR-toggle** it off depending on inheritance rules!
- **Paragraph Mark Run Properties (`pPr/rPr`)**: The invisible `¶` character has its own character properties (`rPr`) which govern empty paragraph height and bullet/number marker font size!
- **Compatibility Flags (`settings.xml -> w:compat`)**: Word carries ~70+ historical compatibility flags (e.g., `compatibilityMode=15`, `useWord2013TrackBottomHyphenation`, `spaceForUL`) that subtly alter spacing and wrapping to avoid reflowing old documents.

---

## 4. OOXML (`.docx`) Package & Relationship Architecture

A `.docx` file is literally a standard **ZIP archive** (you can rename any `.docx` to `.zip` and open it in Windows Explorer) conforming to **OPC (Open Packaging Conventions, ECMA-376 Part 2)**. ZIP provides compression and file containment, XML provides the syntax, and **Microsoft Word** (or any OOXML-compliant engine) acts as the semantic reader and layout renderer.

### Deep Dive: How OPC Indirection Works (Parts, Content Types & `.rels`)

A core rule of OPC is **never hardcode file paths** (like assuming the main document is always at `word/document.xml`). Instead, every `.docx` reader bootstraps through a strict 3-step graph discovery protocol:

1. **Step 1 — Read `[Content_Types].xml` (Type Registry):**
   Maps file extensions (`<Default Extension="png" ContentType="image/png"/>`) and exact part paths (`<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`) to their semantic MIME types.
2. **Step 2 — Read `_rels/.rels` (Root Entry Points):**
   Contains `<Relationship>` entries telling the reader where the main document part, core metadata (`core.xml`), and app stats (`app.xml`) live—resolved by **Relationship Type URI**, not filename.
3. **Step 3 — Follow Part-Specific `*.rels` (e.g., `word/_rels/document.xml.rels`):**
   Every XML part can have its own sibling `_rels/<partname>.rels` file. Inside `word/document.xml`, references to images, headers, styles, and external URLs use opaque IDs like `r:id="rId7"` or `r:embed="rId4"`.

#### Concrete XML Resolution Chain Example (Inline Image + External Hyperlink)

```xml
<!-- 1. _rels/.rels (Package Root -> Main Document) -->
<Relationship Id="rId1"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
  Target="word/document.xml"/>

<!-- 2. word/document.xml (Body references rId4 for an image and rId5 for a link) -->
<w:p>
  <w:hyperlink r:id="rId5">
    <w:r><w:t>Open Spec</w:t></w:r>
  </w:hyperlink>
  <w:r>
    <w:drawing>...<a:blip r:embed="rId4"/>...</w:drawing>
  </w:r>
</w:p>

<!-- 3. word/_rels/document.xml.rels (Maps opaque rIds to internal parts OR external URLs) -->
<Relationship Id="rId4"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
  Target="media/image1.png"/>
<Relationship Id="rId5"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
  Target="https://learn.microsoft.com/"
  TargetMode="External"/>
```

#### Why Microsoft Designed OPC This Way
- **Forward Compatibility & Extensibility:** New features (e.g., 3D models, modern threaded comments, Copilot metadata) simply add new parts + new relationship types; older Word versions safely preserve unknown parts without crashing!
- **Random-Access Lazy Loading:** Because ZIP has a central directory at the end of the file, Word can extract *only* `word/document.xml` and `styles.xml` on open and defer reading heavy `word/media/image*.png` blobs until those pages scroll into view.
- **Unified Across Office & Ecosystems:** The exact same OPC standard powers `.docx`, `.xlsx`, `.pptx`, `.vsdx`, `.xps`, and even `.nupkg` (NuGet packages).

```mermaid
erDiagram
    PACKAGE_ROOT ||--|| CONTENT_TYPES : "defines MIME types via [Content_Types].xml"
    PACKAGE_ROOT ||--|| ROOT_RELS : "entry points via _rels/.rels"
    ROOT_RELS ||--|| DOCUMENT_XML : "rId1 -> word/document.xml"
    ROOT_RELS ||--o| CORE_PROPS : "docProps/core.xml metadata"
    ROOT_RELS ||--o| APP_PROPS : "docProps/app.xml stats"

    DOCUMENT_XML ||--|| DOC_RELS : "word/_rels/document.xml.rels"
    DOC_RELS ||--o| STYLES_XML : "word/styles.xml"
    DOC_RELS ||--o| NUMBERING_XML : "word/numbering.xml"
    DOC_RELS ||--o| SETTINGS_XML : "word/settings.xml"
    DOC_RELS ||--o| FONTTABLE_XML : "word/fontTable.xml"
    DOC_RELS ||--o| THEME_XML : "word/theme/theme1.xml"
    DOC_RELS ||--o{ HEADER_FOOTER_XML : "word/headerN.xml & footerN.xml"
    DOC_RELS ||--o| FOOTNOTES_XML : "word/footnotes.xml & endnotes.xml"
    DOC_RELS ||--o| COMMENTS_XML : "word/comments.xml"
    DOC_RELS ||--o{ MEDIA_ASSETS : "word/media/imageN.png"

    STYLES_XML ||--o{ STYLE_DEF : "basedOn inheritance chain"
    NUMBERING_XML ||--o{ ABSTRACT_NUM : "abstractNumId template"
    ABSTRACT_NUM ||--o{ NUM_INSTANCE : "numId list instance & level overrides"
```

### Physical ZIP Tree of a Typical `.docx`

```text
example.docx (ZIP)
├── [Content_Types].xml          # Maps extensions & part paths to OOXML MIME types
├── _rels/.rels                  # Root relationships (points to word/document.xml)
├── docProps/
│   ├── core.xml                 # Author, title, created/modified timestamps
│   └── app.xml                  # Page/word count hints, Word app version
└── word/
    ├── document.xml             # Main body: <w:body> -> <w:p>, <w:tbl>, <w:sectPr>
    ├── _rels/document.xml.rels  # Maps rId1..rIdN to styles, headers, images, hyperlinks
    ├── styles.xml               # docDefaults + Normal, Heading1..9, Table styles
    ├── numbering.xml            # Multi-level bullet/number definitions (abstractNum -> num)
    ├── settings.xml             # Layout compat flags, zoom, trackRevisions, tab width
    ├── fontTable.xml            # Font metrics hints, PANOSE, fallback families
    ├── theme/theme1.xml         # Major/minor theme fonts (+mj-lt, +mn-lt) & color palette
    ├── header1.xml / footer1.xml
    ├── footnotes.xml / endnotes.xml
    ├── comments.xml
    └── media/image1.png
```

---

## 5. Legacy Binary `.doc` vs. Modern `.docx` Mapping

Studying Microsoft's open `[MS-DOC]` binary spec is illuminating because `.doc` was almost a **direct memory dump of Word's internal C++ structs**:

| In-Memory Word Concept | Legacy Binary `.doc` (`[MS-DOC]`) | Modern OOXML `.docx` (`ECMA-376`) |
| :--- | :--- | :--- |
| File Header & Pointers | **FIB** (File Information Block) in `WordDocument` stream | `[Content_Types].xml` + `_rels/.rels` |
| Piece Table | **Clx / PlcPcd** in `0Table`/`1Table` stream | Flattened into `<w:p>` / `<w:r>` / `<w:t>` XML |
| Character Runs (CHP) | **ChpxFkps** (512-byte Formatted Disk Pages) | `<w:r><w:rPr>...</w:rPr></w:r>` |
| Paragraph Runs (PAP) | **PapxFkps** indexed by CP of `\r` | `<w:p><w:pPr>...</w:pPr></w:p>` |
| Section Properties (SEP) | **PlcfSed** + **Sepx** | `<w:sectPr>` inside last `<w:pPr>` or `<w:body>` |
| Property Deltas | Binary **`sprm`** opcodes (2-byte ID + operand) | Sparse XML child elements inside `<w:rPr>`/`<w:pPr>` |

**Reverse-engineering insight:** When you unzip a `.docx`, you are viewing the serialized projection of Word's internal flat stream + property deltas. Notice how `<w:sectPr>` is placed *inside* the last `<w:pPr>` of a section—that's a direct echo of Word's internal sentinel stream where section properties attach to the terminating section break!
