# Mermaid to Visio

A local-first team workspace converting Mermaid sequence diagrams and ER
diagrams into native, editable Microsoft Visio `.vsdx` files, and Visio ERDs
into the LLD field description (Word) or a conceptual diagram (Visio). It also
converts Word documents to editable YAML and YAML back to Word with your own template. Visio is not required for conversion;
Microsoft Visio is required to edit downloaded files in Visio.

## Run Locally

On this machine, double-click `Start-Local.cmd` in the application folder.
It uses an isolated Node 22 runtime, starts a localhost-only server, and opens
the browser. The first runtime download needs internet; subsequent starts
can reuse npm's cache. Keep the terminal open; stop with Ctrl+C.
If port 5173 is occupied, Vite selects another port and prints the URL.

For a new machine, install Node 22.12+ and run:

```powershell
npm ci
npm run dev -- --host 127.0.0.1
```

Paste source or import `.mmd`/`.txt`, name the diagram, select **Prepare
preview**, then **Download Visio**. The first statement (`sequenceDiagram` or
`erDiagram`) selects the converter; the toolbar loads a sample of each. Editing source invalidates export until
prepared again. Source can also be downloaded as `.mmd`.

## Supported Syntax (Sequence Diagrams)

Every exported object uses one of the 12 UML Sequence masters copied byte-for-byte
from the reference drawing (SHA256s in `src/converter/native/manifest.json`),
except where the table says **plain shape**.

| Mermaid | Visio export |
| --- | --- |
| `participant` / `actor` | Object lifeline / Actor lifeline master |
| `->>`, `->`, `-x` (solid) | Message master |
| `-)` (solid open) | Asynchronous Message master |
| any dashed `-->>`, `-->`, `--x`, `--)` | Return Message master (dashed, open head) |
| `A->>A` self-message | Self Message master; head from its native `User.IsAsync` rule (see below) |
| `-x` / `--x` cross | arrowhead off + **plain shape** X pinned to `EndX/EndY` |
| `activate`/`deactivate`, `+`/`-` | Activation master |
| `alt`/`else` | Alternative fragment + Interaction operands |
| `par`/`and` | Alternative fragment with tag text `par` + operands |
| `loop`, `opt` | Loop fragment, Optional fragment |
| `break` | Other fragment with operator tab `break` + guard |
| `Note left/right/over` | **plain shape** rectangle; the reference has no note master |

`<br/>` gives multiline labels.
Frames nest up to 8 levels.

The following are explicitly rejected, never approximated: `box`, `create`/`destroy`,
`autonumber`, `title`/`accTitle`/`accDescr`, links/properties/details, `rect`,
`critical`, central-connection and other unknown event types,
`%%{}` directives, frontmatter, `@{}` metadata, HTML other than `<br/>`, and
other diagram families.
Limits: 100,000 source characters, 100 KB imported files, 1-30 participants,
1,000 sequence events and 500 messages.

## Editability And Layout

No SVG/image substitutes are used. Each object keeps its master's shape data,
Actions and controls (for example Message / Return Message / Asynchronous toggles
and the lifeline length control). Every message endpoint is glued with
`PAR(PNT(...))` to a native connection point. The point is on the deepest active bar,
or on the lifeline if no bar is active. Root activations are glued to
lifeline points. Nested activations are glued to the parent bar's side points.
Alternative fragments are real containers. Their operands, and nested
fragments, are container members.
Containers paint behind the lifelines. Operands paint above the activation bars,
so guard text (on a white text-only background) is never covered.

Activations use the original Activation master as a 1D shape. Begin is at the
bottom and End at the top, like the reference instances. All 100 inherited
connection points, and any appended instance points (see below), have
precomputed cached values. Self-message loops are 0.25 in wide and
0.5 in tall. The label's text block starts at the loop's outer edge and keeps
the master's own text margin. It is vertically centred on the loop.

Self-message heads use the master's own `EndArrow` formula
`IF(OR(User.IsReturn,User.IsAsync),3,4)`; no `EndArrow` override is written.
`A->>A` keeps `User.IsAsync = 0` (filled). `A-)A`, `A-->>A` and `A--)A` set
`User.IsAsync = 1` (open), so the right-click **Asynchronous** action toggles
the head natively. Dashed self-messages add only a local `LinePattern` dash:
the native `User.IsReturn` flag would also clear `User.IsSelfMessage` and hide
the loop geometry. `-x`/`--x` and `-`/`--` keep `EndArrow = GUARD(0)`.

## Unified Reference Theme

Every export embeds the reference's Parallel theme XML (index 40), its document
settings, and its style sheets. Font table: Calibri, Arial. Snap settings: 65847.
The reference drawing is not modified or needed at runtime.
Shared tokens in `src/converter/theme.ts` define the palette and dimensions.
Only whole-word success/failure guards are colored green/red.

Page size is **21.5 x 24.5 inches** (taller diagrams extend the height in
half-inch steps, see below), with 0.25-inch margins and a
quarter-inch grid. Other page settings: 1:1 scale, the reference layout/ruler
settings, and a Connector layer. (The original file is 16.5 inches tall; the
selected screenshot overrides that.) Text is never scaled down. Labels wrap at
the participant spacing. Layout follows the native quarter-inch (`PITCH`)
connection grid in `src/converter/vsdx.ts`. Export fails with a "split the diagram"
message if any of these happens:

- Participants cannot be compressed to fit 21.5 in (about 18+ participants).
- The diagram would need a page over 150 inches tall (600 quarter-inch levels).
- A nested activation has no matching parent connection point.

Diagrams longer than the lifeline masters' 100 native points (99 quarter-inch
levels, the 24.5-inch page) extend the page height and append instance-only
Connection rows (IX 100+) to each lifeline. Each appended row repeats the
master's own rule, `IF(Controls.Row_1.Y<-dIN,-dIN,Controls.Row_1.Y+MODULUS(...))`
with `d` = (row + 1) quarter inches, so messages glue to native points along the
whole lifeline and the master stays byte-identical.

Activation length is bounded only by the page/lifeline limit above. The
embedded Activation master stays byte-identical, including its 100 Connection
rows: right-edge points reach 49 levels (12.25 in) from the top, left-edge
points 47 levels (11.75 in), because rows 91-99 reuse earlier positions. That
is a template point range, not a bar length limit (a dropped original master
stretches freely in Visio). When a message or nested bar needs a point the 100
rows lack, the converter appends a row to that **instance's** Connection
section only (IX 100+, quarter-inch pitch, glued as `ToPart` 200+). Appended
rows are local, not inherited: X `IF(Width>=dIN,Width-dIN,Width)` (the master's
own even-row rule) and Y copied from a master row on the same edge
(`Height*0` right, `Height*1` left), with cached values. Existing points are
always reused first; nothing is appended when they suffice.

Activation lifetimes must be explicit in Mermaid; they are never guessed:

```mermaid
sequenceDiagram
	actor Source
	participant API
	activate Source
	Source->>+API: Request
	API-->>-Source: Response
	deactivate Source
```

`activate`/`deactivate` and `->>+`/`-->>-` are supported. Unbalanced activations
are rejected. When an activation spans an `alt` block, close it after the block.
Without activation statements, no bars are drawn.

Bar policy: the top is the message that opened the activation, or else the
participant's first message inside it. The bottom is the explicit deactivation
marker's position, never earlier than the participant's last message:

- `-->>-` (or `deactivate` straight after a message) ends at that message's arrow.
- A `deactivate` after other participants' messages ends at the last of those
  messages; idle time is part of the lifetime.
- A `deactivate` after a frame's `end` ends just below the frame footer.

In this example B's bar runs from `call` to `done`, not to `accepted`; the
converter tests cover this idle case and the after-`end` case:

```mermaid
sequenceDiagram
	A->>+B: call
	B-->>A: accepted
	A->>C: later work
	C-->>A: done
	deactivate B
```

If B's work really ends at `accepted`, deactivate B there. An activation with
no messages is one quarter inch long.

The browser preview shares the palette but uses Mermaid's layout. Visio layout
uses the unified native-shape standard; arbitrary diagrams are not pixel copies
of the hand-positioned reference. Review downloads before customer delivery,
especially long labels, Arabic/bilingual text, and printing.

## ER Diagrams (Database Model Diagram)

`erDiagram` exports to the classic Visio **Database Model Diagram** template
(Entity Relationship stencil, Relational notation with crow's feet). The Entity,
View and Relationship masters, the document styles and the page's database
display settings and layers are copied byte-for-byte from the team's reference
ERD (SHA256s in `src/converter/native-erd/manifest.json`); nothing from that
drawing's tables is shipped.

| Mermaid | Visio export |
| --- | --- |
| entity, or `ID["schema.Table"]` alias | Entity master: grey header, then PK compartment, separator line, other columns |
| entity with `:::view` (or `class ID view`) | View master: name and type columns, no key column |
| `type name` attribute | one row: key indicator, name, physical type (`nvarchar(35)`, `decimal(18,4)`, `nvarchar(max)` ...) |
| `PK` | listed first, above the separator; name bold and underlined; indicator `PK` |
| `FK`, `UK` | indicators `FK1`, `FK2` ... and `U1`, `U2` ... numbered per table in source order |
| comment `"FK2"` / `"U1"` on an `FK` / `UK` column | explicit group number, e.g. a composite unique index |
| comment `"NOT NULL"` | bold row (PK rows are always bold); other rows are regular |
| `\|\|` / `\|o` at the parent end | Relationship begin end: exactly one / zero or one |
| `\|\|`, `\|o`, `\|{`, `o{` at the child end | Relationship end: one, zero or one, one or more, zero or more |
| `--` / `..` | identifying (solid) / non-identifying (dashed) relationship |
| relationship label | kept as the relationship's text, hidden like the template's unlabelled lines |
| `direction TB` (default) / `direction LR` | parents above / left of their children |

The parent is whichever end is single (`||` or `|o`), regardless of writing
order. Rejected explicitly: many-to-many relationships (add an associative
table), keys on views, `classDef`/`style`, CSS classes other than `view`,
`direction BT`/`RL`, HTML, directives and frontmatter. Limits: 200 entities,
400 relationships, 300 columns per entity, 128-character names.

```mermaid
erDiagram
    CUS["sales.Customers"] {
        bigint Id PK
        nvarchar(20) Customer_Number UK "NOT NULL"
        nvarchar(250) Name_Ar
    }
    ORD["sales.Orders"] {
        bigint Id PK
        bigint Customer_Id FK "NOT NULL"
    }
    SUM["sales.Customer_Summary_View"]:::view {
        bigint Customer_Id
    }
    CUS ||..o{ ORD : places
```

Editability: every table is a native Entity (or View) group instance with
its header and body sub-shapes; text, tab stops, the PK separator and column
dividers come from the master's own formulas and cached values. Generated
entities carry no add-on model reference, so the master's own rule
(`User.ManualEdits = User.RefShapeGuid=-1`) makes them free-form: designers edit
names, columns and types directly in the shape text, and double-click does not
call the database add-on. The template's database add-on events are kept, so
Visio opens the download as a Database Model Diagram (Database tab, Database
Properties window, stencil). Generated tables are not entries in the add-on's
model, so Database Properties does not list them; tables dropped from the
Entity Relationship stencil are model tables as usual. The add-on's model
master (which embeds the reference schema) is never shipped: its model is an
undocumented binary format. Relationships
are native Relationship instances glued to the whole parent and child entity
(walking glue, as in the reference), so they follow moved tables.

Layout: tables are layered by relationship (parents first), ordered to reduce
crossings and centred over their neighbours; relationships run straight where
two tables overlap, otherwise orthogonally through free channels and corridors
between tables. Tables without relationships, typically views, follow in rows
below. Column widths use Calibri metrics measured against the reference: on
the reference schema, generated heights and line counts match exactly and
tab stops are within 0.09 in. The page is sized to the content with 1-inch
margins. The browser preview uses Mermaid's own ER layout.

Regenerate the template assets from the reference ERD (never commit it):

```powershell
node scripts/extract-erd-template.mjs 'path/to/reference-erd.vsdx'
```

**Manual Visio gate (pending; not customer-ready until passed).** Visio was
not available while building this export; nothing has been opened in Visio
yet. In Visio desktop, open a TEMP copy of a downloaded ERD and confirm:

1. No repair dialog appears and the Database tab does not report errors.
2. Tables show the grey header, PK compartment and separator, bold `NOT NULL`
   rows and both column dividers; views show one divider.
3. Edit a column name and type in a table's text; the table resizes and the
   dividers stay aligned.
4. Move a table: its relationships stay glued and re-route to its edges.
5. Crow's-foot ends match the Mermaid cardinalities; identifying lines are solid.
6. Drop a new Entity from the stencil; the database add-on handles it normally.
7. Save, close, reopen; repeat steps 3 and 4.

## ERD → Word (LLD Detailed Field Description)

The **ERD → Word** switch in the header opens a separate converter in the other
direction: a Visio ERD (`.vsdx`, the source of truth) becomes the LLD's
"Detailed Field Description" section as a Word `.docx`, with one bulleted
heading and one 4-column table per database table. It does not use Mermaid,
AI services or licences; everything runs in the browser (`src/lld/`).

1. **Open Visio ERD**: every page's Entity/View groups are read. Column text is
   read with its character runs, so NOT NULL comes from the bold style of each
   column name (PK columns are always Required), even when Visio splits `PK`,
   the name and the type into separate runs. Lines without a key column
   (`name<TAB>type`) are kept. Relationships come from the glued connectors
   (parent at Begin, child at End), and each FK column is matched to its parent
   by a typo-tolerant name similarity (difflib ratio ≥ 0.75).
2. **Review**: descriptions are filled automatically from the ERD alone, as
   short possessive phrases ("Bill's due date", "Bill that the bill timeline
   belongs to (ref. Bills)", "Bill's status (lookup value)"); Id and audit
   columns use a built-in dictionary. Columns whose purpose the name does not
   make clear are highlighted for checking. Edit group titles, table group and
   order, headings, descriptions and Required/Optional overrides. Untick
   **Fill descriptions automatically** to keep only the dictionary and the FK
   and lookup fallbacks.
3. **Reuse**: download `descriptions.json` and upload it again when the ERD
   changes; it uses the reference format (`module`, `groups`, `common`,
   `tables` with `_entity` and `_uncertain`), plus `_display` (heading) and
   `_required` (R/O overrides).
4. **Export Word** saves `<Module>_LLD_Detailed_Field_Description.docx`: A4,
   1-inch margins, Calibri 11; navy headings; a real `▪` bullet per table;
   fixed 2900 | 1800 | 1250 | 3076 DXA columns with a repeated navy header row,
   `#8EAADB` borders and rows that do not split; Data Type with `(PK, FK, UK)`
   tags; R/O, or `-` for views under "Referenced Views". Options: include
   views (on), friendly data types (off).

The **validation report** lists missing and uncertain descriptions, FKs without
a resolvable parent, connectors not glued to two tables, schema prefixes that
look alike (`bil.` / `bill.`), likely typos (a column word or name one edit away
from a more common one, such as a misspelled `Notification` or
`Concurrency_Stamp`) and columns that are Required in some sibling tables but
Optional in others. It can be downloaded as text.

Acceptance tests against the client's Billing ERD live with its fixture in the
git-ignored `samples/lld-export/` folder (`billing-acceptance.test.ts` next to
`Billing_ERD.vsdx`, optionally `schema.expected.json`), so the client's schema
is never committed; `npm test` runs them where they exist. Committed tests use
a synthetic ERD with the same edge cases.


## ERD → Conceptual (UML Class conceptual diagram)

The **ERD → Conceptual** switch turns a Visio ERD (`.vsdx`) into a conceptual
diagram in Visio, drawn with the UML Class shapes of the team's conceptual
template: one rectangle per business entity inside a dashed module boundary,
joined by glued Composition, Association and Directed Association connectors
with multiplicities. No AI, keys or services: the rules below run in the
browser (`src/conceptual/`).

1. **Open Visio ERD**: tables become entities (views are left out) with
   business names: schema dropped, words spaced and singular
   (`bil.Bill_Requests_Revenue_Entries` → "Bill Request Revenue Entry").
2. **Rules** for each ERD relationship (parent → child):
   - **Composition** ("owns") when the parent owns the child: the child's FK to
     it is NOT NULL, and when there are several mandatory parents the owner is
     the one whose name the child extends (`Report` → `Report_Details`).
     An entity that keeps parts of its own is an aggregate root and is never
     composed into another one.
   - **Directed Association** from the child to a pure reference entity (one
     that is not a root and has no parents of its own).
   - **Association** otherwise.
   - Multiplicities: `1` or `0..1` at the parent from the FK's nullability; the
     child end follows the ERD's crow's foot (`1`, `1..*`, `*`, `0..1`).
3. **Review**: rename or exclude entities (their relationships are skipped),
   and change each relationship's kind, direction, label and multiplicities.
4. **Download Visio** saves `<Module>_Conceptual_Diagram.vsdx`. Entities are
   placed in layers by ownership; the connectors use walking glue, so moving a
   rectangle in Visio drags its lines and multiplicities with it.

The masters, styles and themes are copied byte for byte from the conceptual
template by `scripts/extract-conceptual-template.mjs` (SHA-256 checked); the
template's own diagram is never read out.

## Word → YAML and YAML → Word

**Word → YAML** turns an existing `.docx` into readable YAML to work on;
**YAML → Word** writes it back as a `.docx` with your own Word template. Both run
in the browser (`src/wordyaml/`): no upload, no AI.

1. **Word → YAML**: open a `.docx`. Headings, paragraphs, bold/italic/underline,
   links, nested and numbered lists, tables (merged cells, header rows, widths,
   shading), pictures, captions, code, contents lists, page breaks, landscape
   sections and Arabic text are kept. With pictures the download is a ZIP
   (`.yaml` + `media/`), or one YAML file with the pictures inside it.
2. Edit the YAML in the app (**Edit and convert**) or in any editor.
3. **YAML → Word**: open the YAML or ZIP, choose the template once (it is remembered
   in this browser only, IndexedDB) and select **Download Word**.

```yaml
format: word-yaml/1
title: Billing LLD
fields: { author: Design Team, Version: "1.2" }   # fills {{author}} and {{Version}}
content:
  - heading: Introduction
    level: 1
  - paragraph: Uses **bold**, *italic*, <u>underline</u> and [links](https://example.com).
  - list: [First, Second]
    type: number            # bullet, number, outline (1.1), letter, roman
  - table:
      - [Field, Type]
      - [Id, { text: bigint, shade: D9E2F3 }]   # also colspan, rowspan, align
    header_rows: 1
    widths: [40, 60]
  - image: media/image1.png
    width: 12cm
  - orientation: landscape
  - page_break: true
```

Mistakes are reported with their line number. Values stay as typed (`1.10`, `007`).

**How the template is used**

- Its styles, header, footer, page setup, cover and numbering are kept. Content
  replaces a `{{content}}` paragraph if there is one; otherwise everything from
  the template's first heading on is treated as sample text and replaced.
- `{{title}}`, `{{date}}` and `{{any field}}` are filled in the body, headers and
  footers, as are Title/Subject/Author content controls and document-property fields.
- Tables copy the look of the template's first sample table; bullets, numbers and
  the body text style are also taken from its sample text.
- Contents lists show the new headings. Word asks to update fields on opening:
  choose **Yes** to get the page numbers.
- `front_matter` (everything before the document's first heading) is skipped when
  the template has its own cover; a checkbox includes it.

**API definition cards → OpenAPI.** When the Word document holds API definition cards
(tables with API Name, End Point, request/response elements, samples and error codes),
Word → YAML produces **OpenAPI 3.0.3** (`src/openapi/`) for Swagger, Postman or a gateway;
the **Format** list switches back to the document YAML. YAML → Word recognises `openapi:`
files, also ones not made here, and writes one card per operation with your template.
Card details without a place in OpenAPI are kept in `x-` fields (`x-user-story`, `x-usage`
for conditional fields, `x-error-codes`, `x-change-log`, `x-card-order` ...). Problems in the
source, such as sample JSON that is not valid or an end point listed twice, are reported.

**Limits, reported in the app when they apply**: headers/footers and comments are not
converted; tracked changes are accepted; text boxes move into the flow; footnotes become
`[Note: ...]`; equations become plain text; charts, SmartArt and shapes without text are
left out; embedded Visio/Excel objects keep only their picture. Empty paragraphs are
dropped. Old `.doc`, password-protected and macro-enabled template files are refused.
Limit: 50 MB per file.

## Privacy And Hosting

Parsing and conversion run in the browser: no AI calls, diagram uploads,
analytics, automatic source persistence or external fonts. Reloading discards
unsaved source. Input is restricted and SVG/CSS filtered before display.

```powershell
npm run build
```

Deploy **the contents of `dist`** to Azure Static Web Apps, Cloudflare Pages,
or an approved internal HTTPS server. The app targets the site root; configure
Vite `base` and rebuild for subpath hosting. Prefer an identity-protected team
site; authentication is not implemented in this local release. Do not publish
the source folder or expose Vite dev/preview servers publicly. Disable diagram
logging and third-party analytics. The `main` branch is deployed to Vercel and
GitHub Pages (subpath build with `--base`, see `.github/workflows`).

Research extracts of the original drawing have been removed from `samples/`.
The embedded native assets contain no docProps, thumbnail, customXml, user
names or e-mail addresses. Ship only the contents of `dist` (plus this README
and the generated sample if wanted); never ship the original reference drawing,
`node_modules`, test reports or the source folder.

## Verification

```powershell
npm test
npm run lint
npm run build
$env:PLAYWRIGHT_START_SERVER = '1'
npm run test:e2e
```

Browser tests use installed Edge (set `PLAYWRIGHT_CHANNEL=chrome` where Edge is
not installed) and start/reuse a localhost server. They cover
native downloads, imports, invalid input, stale-operation races, line styling,
nonblank images, desktop/mobile layouts and the ER sample download. Mermaid is
pinned because its sequence and ER DBs are version-specific. KaTeX is overridden to patched 0.18.2;
rerun tests when updating these dependencies.

Latest results (Node 22.23): 124 committed unit tests (sequence, ER,
ERD → Word, ERD → Conceptual, Word ↔ YAML and OpenAPI) plus 3 local Billing ERD acceptance tests (the
`schema.expected.json` comparison is skipped until that golden file is added),
lint, `tsc -b` and `vite build` all pass; the 23 browser workflows (2 of them use the local Billing ERD), including
a check that no request leaves the app, pass in Chrome (Edge was not available
for these runs). The `yaml` package was added for
Word ↔ YAML.

The sample `samples/CreateBillRequest.vsdx` contains:

- 7 participants (1 Actor lifeline, 6 Object lifelines)
- 21 messages: 6 Message, 7 Self Message, 8 Return Message
- 7 Activations (Source, IAG and SR are deactivated after the outer `alt`, so
  their bars end just below its footer)
- 2 nested Alternative fragments with 4 operands
- 56 Connects

The Visio 16 COM check (`samples/CreateBillRequest.verification.json`) confirmed:

- `failures: []`
- All 12 masters match the original masters' UniqueIDs. Style sheets and snap
  settings (65847) also match.
- Dropping every original master reused the embedded ones: 12 masters, no
  duplicates.
- 2,415 cached position, size, angle, Begin/End and connection-point values
  match Visio's own recalculation. Text/font measurement is approximate and is
  not claimed identical; Visio recalculates it. Unsupported formulas fall back
  to the master cache only for non-geometry cells; a placement, size or
  connection formula the engine cannot evaluate fails the export.
- Activation orientation and container membership are correct.
- 56/56 endpoints stayed glued after a lifeline move done through the API, and
  again after save and reopen.
- Separate TEMP COM probes: `A->>A`, `A-)A`, `A-->>A`, `A--)A` all inherit the
  original `EndArrow` formula; triggering the Asynchronous action flips
  `User.IsAsync` and the head (4<->3) both ways, and the loop stays visible.
  `A-xA` keeps `GUARD(0)`. The idle and after-`end` lifetime cases render
  glued with the bar bottoms described above. First interaction operands carry
  the `LISTORDER()`-derived hidden divider (`NoShow = 1`) in their cache.

`samples/CreateBillRequest.png` and `samples/Activation-detail.png` are
Visio-rendered from the same run. `samples/SelfMessage-detail.png` is a Visio 16
`Shape.Export` of the current sample's native Self Message (`Message.15`,
"12. Create bill and timeline entry"), taken from a read-only TEMP copy; the
lifetime/async fix does not change that filled self-message or the Billing bar.

**Manual release gate (pending; not customer-ready until passed).** The COM
check moves a lifeline through the API only; no mouse/UI edit has been verified.
In Visio desktop, open a TEMP copy of `samples/CreateBillRequest.vsdx` and:

1. Confirm no repair dialog appears.
2. Select an Activation bar; drag its top handle, then its bottom handle. The
   attached message endpoints must stay glued.
3. Drag the bar body along its lifeline; it must remain glued and keep its
   messages attached.
4. Detach a message endpoint, then re-glue it to a bar or lifeline point.
5. Right-click a lifeline: the native Actions (for example Show Actor /
   Show Destruction) must work.
6. Resize an Alternative fragment; operands and the nested fragment must stay
   members. Drop a new shape inside and confirm it becomes a member.
7. Drag a Self Message text control; the label must move natively.
8. Save, close, reopen; repeat steps 2 and 4 and confirm glue persists.

Record the Visio version, result and tester for each step. Other Visio versions
and Visio for the web are not certified. The export is a structural
native-fidelity match, not a pixel copy of the hand-drawn reference.

Regenerate the sample and repeat the optional Windows/Visio COM check:

```powershell
$env:WRITE_SAMPLE = '1'
npm test -- src/converter/vsdx.test.ts
Remove-Item Env:WRITE_SAMPLE
& ./src/converter/verify-visio.ps1 -OriginalPath 'path/to/reference.vsdx'
```

The COM check needs Windows and installed Visio (browser conversion does not).
It opens the reference read-only (it is SHA-guarded) and edits only TEMP
copies. `-OriginalPath` (or `$env:M2V_REFERENCE_VSDX`) is required; there is no
default path. Architecture and scope decisions are in `PLAN.md`.
On machines with slow default Vitest workers, append
`--pool=forks --maxWorkers=1 --no-file-parallelism` to the test command.
