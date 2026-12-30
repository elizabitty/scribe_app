# Scribe — Developer Notes

Reference for Claude Code sessions. Read this before making changes.

---

## Project structure

```
scribe-app/
  electron/
    main.js          ← Electron main process: window, IPC handlers, file I/O, API proxy
    preload.js       ← Context bridge: exposes window.scribe.* to the renderer
  src/
    main.jsx         ← React entry point (just mounts WritingApp)
    WritingApp.jsx   ← The entire app. One big component + top-level helpers. ~4500 lines.
  index.html         ← Vite entry point
  vite.config.js     ← Builds React → dist/ for Electron to load
  package.json       ← Scripts: dev, build:mac, build:win, build:linux
```

Everything interesting lives in `src/WritingApp.jsx` and `electron/main.js`.

**The scene editor is TipTap (ProseMirror), not a textarea.** Scene content is stored as **HTML**, not plain text. Key deps: `@tiptap/react`, `@tiptap/starter-kit`, `@tiptap/extension-underline`, `@tiptap/pm`. Inline highlighting (crutch words, insight metrics) is done with ProseMirror `Decoration`/`DecorationSet` plugins, not DOM hacks. Notes are still plain-text `<textarea>`s.

> **NOTE:** Several sections of this doc predate the current code and describe the old plain-`<textarea>` / flat-`manuscripts` design. The most current/authoritative sections are the ones below marked with dates or describing **projects**, **TipTap**, **prose insights**, **character registry/aliases**, and **scene snapshots**. When old and new conflict, the new wins.

---

## Running and building

```bash
npm install          # first time only
npm run dev          # dev mode: Vite + Electron together, hot reload works
npm run build:mac    # → dist-electron/*.dmg
npm run build:win    # → dist-electron/*.exe
npm run build:linux  # → dist-electron/*.AppImage
```

Dev mode opens DevTools in a detached window automatically.

---

## Data model

Everything is one JSON blob. In Electron it saves to `~/Documents/Scribe/` (manuscripts JSON). In browser it uses `localStorage` with key `writersapp_data_v3`.

**Top level is now PROJECTS, not manuscripts.** A project holds one book or a whole series (its `manuscripts[]`). The old flat `{ manuscripts, activeManuscriptId }` shape is auto-migrated into a single "My Project" by `migrateLoadedData()` on load. The storage key is still `writersapp_data_v3` — the projects wrapping is handled by normalization, not a key bump.

```
{
  projects: [
    {
      id: string,                    // uid()
      title: string,                 // e.g. "Untitled Project"
      createdAt: number,
      activeManuscriptId: string | null,
      manuscripts: [
        {
          id: string,
          title: string,
          created: number,
          activeDraft: string,         // key into drafts{}
          draftOrder: string[],        // ordered draft keys, e.g. ["draft1", "id_..."]
          drafts: { "draft1": Draft, "<uid>": Draft, ... },
          notes: { plot: NoteFile[], characters: NoteFile[], settings: NoteFile[], misc: NoteFile[] },
          killedDarlings: KilledDarling[],
          goals: Goals,                // WORD COUNT goals, unrelated to sceneGoals
          sceneGoals: { [sceneId]: { overall, scene, author } },                    // author's, shared by all drafts
          sceneGoalGuesses: { [sceneId]: { overall, scene, author, sourceHash } },  // AI's blind reading, cached
        }
      ]
    }
  ],
  activeProjectId: string | null,    // null = launch on the projects landing page
  settings: {
    personalCrutchWords: { id, text }[]   // user's always-flagged crutch words (global)
  }
}
```

**`activeProjectId` is always reset to `null` on load** — the app always launches on the projects landing page. `data.settings.personalCrutchWords` is global (not per-manuscript) and feeds the crutch-word insight.

### Reading the active project / manuscript

```js
const activeProject    = data.projects.find(p => p.id === data.activeProjectId) || null;
const activeManuscript = activeProject?.manuscripts.find(m => m.id === activeProject.activeManuscriptId);
```

`setProjData(updater)` is the helper that mutates only the active project's manuscript list (it merges a manuscripts-shaped `next` back into the nested projects structure). Use it instead of hand-writing the nested `setData`.

### Draft shape

```
Draft {
  id: string,
  label: string,                  // e.g. "Draft 1", "Draft 2 — Edit"
  type: "draft1" | "draft_n",     // draft1 = first draft; draft_n = all subsequent
  draftType: "draft1" | "edit" | "rewrite",
  draftNumber: number,            // 1, 2, 3...
  sourceDraftKey: string,         // which draft this was created from (undefined on draft1)
  acts: Act[]
}

Act { id, title, chapters: Chapter[] }
Chapter { id, title, scenes: Scene[] }

Scene {
  id: string,
  title: string,
  content: string,                // HTML (TipTap) — NOT plain text. Use htmlToText() for word count / AI / search.
  wordCount: number,              // cached, recomputed on every change
  dailyWords: { "YYYY-M-D": number },   // words written on each day (per scene, can decrease)
  timestamps: { [charIndex]: number },  // when each character was written (Draft 1 only, used for 12-hour lock)
  prevDraftContent: string,       // snapshot of parent draft's content at creation time (draft_n only)
  rewriteSummary: { text, sourceHash },  // AI summary of prevDraftContent (rewrite drafts only, see "Rewrite summaries")
  snapshots: Snapshot[],          // restorable version history (see "Scene version snapshots")
}

Snapshot {
  id: string,
  content: string,                // HTML at capture time
  wordCount: number,
  createdAt: number,
  auto: boolean,                  // true = automatic (throttled) capture; false = manual "Snapshot now"
  label: string | null,          // e.g. "before restore"
}
```

**HTML helpers** (top of file): `plainTextToHtml(text)` (wraps legacy plain text, passes through existing HTML), `htmlToText(html)` (strips tags/entities — used for word count, AI prompts, find/replace), and `replaceTextInHtml(...)` / `replaceAllTextInHtml(...)` (replace matches inside HTML while preserving inline formatting).

### NoteFile shape

```
NoteFile { id: string, title: string, content: string }
```

Notes are per-manuscript and NOT per-draft. They travel unchanged across all drafts. The four sections (plot, characters, settings, misc) are fixed; files within each section are user-created.

### KilledDarling shape

```
KilledDarling {
  id: string,
  killedAt: number,               // timestamp
  type: "scene" | "chapter",
  label: string,                  // e.g. "Draft 2 — Edit — Chapter 3 — Scene Title"
  draftLabel: string,             // e.g. "Draft 2 — Edit"
  draftNumber: number,
  actTitle: string,
  chapterTitle: string,
  content: string | null,         // scene text (type === "scene")
  scenes: Scene[] | null,         // chapter's scenes (type === "chapter")
}
```

### Goals shape

```
Goals {
  enabled: boolean,
  manuscriptTarget: number | null,    // total word count goal for the manuscript
  dailyTarget: number | null,         // daily writing goal
  dailyProgress: { "YYYY-M-D": number }  // accumulated new words per day (never decreases)
}
```

`goals.dailyProgress` differs from `scene.dailyWords` — it only accumulates positive word deltas. Deletions do not reduce it. This makes it reliable as a "words written today" counter for the goal display.

---

## Draft lifecycle

### Creating a new draft

`createNextDraft()` always branches from `activeManuscript.activeDraft` (which must be the latest). It:
1. Deep-clones the source draft's structure (all acts/chapters/scenes)
2. Sets `prevDraftContent = sc.content` on every scene (freezes the parent's text at creation time)
3. For **rewrite** mode: clears `sc.content` to empty string
4. For **edit** mode: keeps `sc.content` as-is (starts as a copy of the parent)
5. Resets `dailyWords`, `timestamps`, and `wordCount` on every scene
6. Appends the new draft key to `draftOrder`
7. Sets `activeDraft` to the new draft

**IMPORTANT:** "New draft" button is only shown when `activeDraft === draftOrder[last]`. You cannot branch mid-chain. This is intentional.

### Deleting a draft

Only the **latest** draft can be deleted (the last entry in `draftOrder`). Draft 1 can never be deleted. `deleteLatestDraft()` removes the draft key from `draftOrder`, removes its entry from `drafts{}`, and sets `activeDraft` to the new last draft. A confirmation modal is shown first.

### Propagation (parent edits flowing downstream)

When you edit a scene in any draft, after a 600ms debounce, `propagateToNextDraft()` runs. It:
- Finds the draft immediately after the current one in `draftOrder` (one step only, not cascading)
- Updates that next draft's matching scene's `prevDraftContent` with the new text
- If the next draft is `draftType === "edit"`, it also updates `sc.content` (edit mode mirrors its parent)
- If the next draft is `draftType === "rewrite"`, it only updates `prevDraftContent` (the summary source), NOT `sc.content`

Scene IDs are preserved across drafts — the clone operation copies them, so the same scene ID exists in every draft. This is how `propagateToNextDraft` matches scenes across drafts.

---

## Draft 1 deletion lock

Draft 1 has a rule: text older than 12 hours cannot be deleted. The goal is forward momentum.

**How it works:**
- Every character typed in Draft 1 gets timestamped in `sc.timestamps[charIndex] = Date.now()`
- On every `onChange`, if `newContent.length < oldContent.length` AND we're in Draft 1 AND it wasn't a paste:
  - `getProtectedSegments()` scans timestamps to find contiguous ranges of locked characters
  - `canDelete()` checks that every locked segment still appears as a substring in the new content
  - If any locked segment is missing → revert the textarea, shake Wordsworth, show a warning
- **Paste bypass:** `isPasting` is a `useRef` that gets set to `true` on `Cmd/Ctrl+V` keydown. The change handler checks and clears it. This allows pasting over selected text even if it removes characters.

**Known limitation:** The lock is good-faith friction, not cryptographic. A sufficiently determined writer could retype content to satisfy the substring check. This is intentional — it's about mindset, not enforcement.

---

## Structure editing

Scenes and chapters can be added, deleted, renamed, and reordered in **all drafts** (including Draft 1). Acts can only be added in Draft 1.

### Adding
- `+ scene` and `+ chapter` buttons appear in the sidebar structure tree for all drafts.
- `+ act` is shown only in Draft 1.

### Deleting — Kill Your Darlings
Deleted scenes and chapters are never hard-deleted. They go into `manuscript.killedDarlings[]`. A small `✕` icon appears on each scene/chapter row in the sidebar. See the **Kill Your Darlings** section below.

### Renaming
- **Double-click** a chapter or scene label in the sidebar to rename it inline.
- `renamingStructureId` state holds the id of the item being renamed; `renameValue` holds the input value (shared with note renaming).
- Enter or blur confirms; Escape cancels.
- `renameChapter(actId, chapterId, newTitle)` and `renameScene(actId, chapterId, sceneId, newTitle)` use `mutateActiveDraft()`.
- Scene sidebar labels always show `sc.title` (not a content preview).

### Drag-to-reorder
- Scenes are draggable within their chapter; chapters are draggable within their act.
- Uses the HTML5 Drag and Drop API. `dragItemRef` and `dragOverItemRef` are refs (not state) to avoid re-render overhead. `dragOverId` is state — it drives the visual drop-target highlight (2px accent top border).
- `handleDrop()` calls `mutateActiveDraft()` to splice the item to its new position.
- `draggable` is set to `false` while a rename input is active to prevent accidental drags while typing.

### Compiled structure view
Clicking an **act** or **chapter** label in the sidebar opens a read-only compiled view of all text under that level in the main area.
- Act view: all chapters with large centered `CHAPTER N` headings and ~35vh spacing between them; scenes separated by `* * *` dinkus.
- Chapter view: scenes separated by `* * *` dinkus only.
- Clicking the ▼/▶ arrow still just collapses/expands the tree (independent of selection).
- State: `activeStructureView: { type: "act"|"chapter", actId, chapterId? } | null`

---

## Kill Your Darlings

Deleted scenes and chapters land in `manuscript.killedDarlings[]` instead of being permanently removed.

- A **Kill Your Darlings** section appears in the sidebar below Notes, but only when the array is non-empty.
- Each item is labeled `Draft N — Chapter N — Scene title` (or `Draft N — Chapter N (Chapter title)` for chapters).
- Clicking an item opens a **read-only** view in the main area showing the content.
- `✕` next to an item permanently deletes just that one.
- "clear all" in the section header wipes the whole list.
- `killedDarlings` is cleared on manuscript switch and draft switch.

**Functions:** `killScene(actId, chapterId, sceneId)`, `killChapter(actId, chapterId)`, `deleteKilledDarling(id)`, `clearKilledDarlings()`

---

## Wordsworth

Wordsworth is the AI writing assistant in the right panel, only visible in Draft 1.

**Note on naming:** The assistant was originally called "Clipwright". It was renamed to "Wordsworth" in both the UI and all internal code. All state variables, functions, and constants use the `wordsWorth` / `WORDSWORTH` prefix. There should be no remaining `clippy` / `CLIPPY` references anywhere.

**Passive behavior:** Shows milestone messages at 100/300/500/1000/2000 words per day. "Get a suggestion" button cycles through pre-written absurd suggestions from `WORDSWORTH_SUGGESTIONS[]`.

**Active writing (the three buttons):**
- `sentence_finish` — completes the last unfinished sentence, nothing more
- `sentence` — writes one new continuation sentence
- `paragraph` — writes 3–5 sentences

All three call `wordsWorthWrite(mode)` which:
1. Builds context from `getManuscriptContext()` — all non-empty scene content in the current draft, capped at ~2000 chars
2. Constructs a prompt with hard rules for bad writing (tortured metaphors, unnecessary adverbs, irrelevant details, body parts doing impossible things)
3. Calls the API with streaming
4. Shows the streamed result in a preview card
5. User clicks "Insert ↓" (`insertWordsWorthDraft()`, appends to scene via `handleContentChange`) or "Discard" (`discardWordsWorthDraft()`)

**Streaming in Electron vs browser:**
- Electron: uses `window.scribe.apiChatStream()` which sends IPC events (`api:streamChunk`, `api:streamDone`, `api:streamError`) back to the renderer. Listeners are registered via `window.scribe.onStreamChunk()` etc. `window.scribe.removeStreamListeners()` must be called before each new stream to avoid stacking listeners.
- Browser: uses the Fetch API's streaming reader directly.

---

## Find & Replace

`Cmd/Ctrl+F` (or the `⌕ Find` toolbar button) opens a find bar below the toolbar.

- Searches across **all scenes in the current draft** (not just the active scene).
- `findMatches` is a `useMemo` computed from `findQuery` and `activeDraft` — updates reactively as the user types or edits.
- Each match: `{ sceneId, actId, chapterId, start, end }`.
- Navigating to a match in a different scene calls `setActiveSceneId()` and stores `{ start, end }` in `pendingSelectRef`. A `useEffect` watching `activeSceneId` then fires `editorRef.current.setSelectionRange()` after the textarea renders.
- Replace row is toggled with a "Replace" button in the find bar. **Replace** substitutes the current match; **Replace All** uses a case-insensitive regex across all scenes and updates `wordCount` on each affected scene.
- Escape or `✕` closes the bar.

---

## Word count goals

Per-manuscript goals configured via `◎ Goals` in the toolbar. Stored in `manuscript.goals`.

**Manuscript goal:** Compares the latest draft's word count against a target. If the latest draft was branched from a source draft that already exceeded the target, the denominator automatically raises to `max(target, sourceDraftWordCount)`. This reflects the intent: "match or exceed your last draft."

**Daily goal:** Tracks `manuscript.goals.dailyProgress[today]` which accumulates **only positive word deltas** from `handleContentChange`. Deletions never reduce it. Turns green when hit.

**Progress bar strip:** When goals are enabled, a thin strip with progress bars appears between the toolbar and main content area. Both bars animate as you write and turn green on completion.

**`totalWordsInDraft(draft)`** is a top-level helper function that sums all `scene.wordCount` values across all acts/chapters/scenes.

---

## Auto-save indicator

The toolbar shows `✓ Saved` or `Saving…` reflecting the save state.

- `saveStatus` state: `"saved" | "saving"`
- `saveStatusTimerRef` — cleared and reset on each save to avoid stale "saving" state
- The save effect sets `"saving"` immediately, then sets `"saved"` after 800ms via `setTimeout`
- The initial load is gated by `dataLoaded` so the indicator doesn't flash on startup

---

## Electron IPC architecture

The Anthropic API key **never touches the renderer process**. Security model:

```
Renderer (WritingApp.jsx)
  → window.scribe.apiChat(payload)     [via contextBridge]
  → ipcRenderer.invoke("api:chat")

electron/main.js
  → reads api-key.txt from disk
  → makes HTTP request via electron.net
  → returns response to renderer
```

`window.scribe` is exposed via `contextBridge` in `preload.js`. The renderer has no access to Node.js, the filesystem, or `ipcRenderer` directly. This is the correct Electron security model (`contextIsolation: true`, `nodeIntegration: false`).

**All IPC channels** (mirror in `electron/preload.js` → `window.scribe.*`):
- `data:load` / `data:save` — read/write the manuscripts JSON
- `api:getKey` / `api:saveKey` — read/write api-key.txt
- `api:chat` — non-streaming API call, returns full response
- `api:chatStream` — streaming API call; sends `api:streamChunk` / `api:streamDone` / `api:streamError` events back
- `export:docx` — opens native save dialog, writes buffer to disk
- `import:openDocx` — native open dialog → returns `{ cancelled }` or `{ fileName, bytes }` for docx import
- `app:openDataFolder` — opens ~/Documents/Scribe/ in Finder/Explorer
- `backup:list` / `backup:restore` — list available daily backups and restore one
- `menu:find` / `menu:export` — main → renderer menu triggers (`onMenuFind`, `onMenuExport`)

**`window.scribe.platform`** exposes `process.platform` for OS-specific UI.

> **When you change `preload.js` or `main.js`, the Electron main process does NOT hot-reload** — you must fully quit and relaunch the app. Only the renderer (WritingApp.jsx) hot-reloads via Vite HMR.

---

## IS_ELECTRON detection

```js
const IS_ELECTRON = typeof window !== "undefined" && !!window.scribe;
```

`window.scribe` is injected by `preload.js` only in Electron. In the browser (or the Claude.ai artifact version), it's undefined. Every API call, data save, and export has an `if (IS_ELECTRON) { ... } else { ... }` branch. When adding new features that need native capabilities, follow this pattern.

---

## Main view routing

**Top-level shell:** before any manuscript is open, the app shows a **projects landing page** (when `activeProjectId === null`) listing all projects. Selecting a project (`selectProject(id)`) reveals its sidebar; `goToProjects()` returns to the landing page. Within a project there's also a per-book **Dashboard** view (`dashboardManuscriptId`) that shows the insights rollup. `selectProject` / manuscript switches call `resetActiveSelections()`.

Inside an open manuscript, the main content area is a ternary chain. Priority order:

1. **Structure view** (`isStructureView`) — compiled read-only view of an act or chapter
2. **KYD view** (`isKydView`) — read-only view of a killed darling item
3. **Notes view** (`isNotesView`) — editable note file
4. **Scene editor** (`activeScene`) — the main writing textarea
5. **Placeholder** — "select a scene to start writing"

`activeStructureView`, `activeKilledDarlingId`, `activeNote`, and `activeSceneId` are all cleared when switching manuscripts or drafts. Selecting a scene clears all the others.

---

## Word export

`exportToDocx(draftKey)` in WritingApp.jsx uses the `docx` npm library (not server-side).

Structure of exported document:
- Title (48pt Georgia bold)
- Draft label (24pt Arial grey)
- Acts → Heading 1 (36pt Arial bold)
- Chapters → Heading 2 (28pt Arial bold)
- Scenes → centered "◆ Scene title ◆" separator (18pt Arial grey)
- Scene body → 24pt Georgia, first-line indent 720 DXA (0.5 inch), double-newlines become paragraph breaks, single newlines become soft returns within a paragraph

Scenes with empty content are skipped entirely.

In Electron: calls `window.scribe.exportDocx(buffer, filename)` which triggers a native save dialog and reveals the file in Finder/Explorer after saving.
In browser: creates a Blob and triggers a `<a download>` click.

---

## State management

There is no Redux, Zustand, or external state library. Everything is `useState` in the single `WritingApp` component. The main data state is:

```js
const [data, setData] = useState({ manuscripts: [], activeManuscriptId: null });
```

All mutations go through `setData((prev) => ...)` with deep cloning of the affected sub-tree (`deepClone()` = `JSON.parse(JSON.stringify(obj))`). This is intentionally simple and works fine at this scale.

**Key derived values** (computed from `data` on every render, not stored in state):
```js
const activeProject = data.projects.find(p => p.id === data.activeProjectId);
const activeManuscript = activeProject?.manuscripts.find(m => m.id === activeProject.activeManuscriptId);
const activeDraft = activeManuscript?.drafts[activeManuscript?.activeDraft];
const activeScene = findSceneInDraft(activeDraft, activeSceneId);
const isDraft1 = activeDraft?.type === "draft1";
const isEditMode = activeDraft?.draftType === "edit";
const isRewriteMode = activeDraft?.draftType === "rewrite";
const isLatestDraft = activeManuscript?.activeDraft === activeManuscript?.draftOrder[last];
const killedDarlings = activeManuscript?.killedDarlings || [];
const findMatches = useMemo(...); // computed from findQuery + activeDraft
// goal values: goalsEnabled, latestDraftWords, manuscriptGoalTarget, dailyGoalTarget, todayGoalWords
```

**Save behavior:**
- `dataLoaded` ref starts false, set to true after initial async load
- The save effect is gated: `if (!dataLoaded) return` — prevents overwriting saved data with the empty initial state before load completes
- Saves on every `data` change after load
- `saveStatus` state ("saved" | "saving") drives the auto-save indicator in the toolbar

---

## Notes system

Notes are per-manuscript (not per-draft). The four sections — plot, characters, settings, misc — are hardcoded. Users can add unlimited named files within each section.

`activeNote` state: `{ section: "plot" | "characters" | "settings" | "misc", fileId: string } | null`

When `activeNote` is non-null, the main area shows the notes editor instead of the scene editor.

**Renaming (race-free `RenameInput` component):** Inline renaming of note files — and the note header — goes through the shared `RenameInput` component (defined just above `WritingApp`). It exists because the naive `autoFocus` + `onBlur` approach had a focus/blur race: clicking a pencil button that unmounts itself and mounts an `autoFocus` input causes the browser to instantly blur the new input. `RenameInput` instead keeps the input mounted and commits on **Enter / Escape / outside-document mousedown** (a capture-phase `mousedown` listener added on a 60ms delay), never on `onBlur`. It guards against double-commit with a `doneRef`.

- Triggers: **double-click** the note name (`onMouseDown` checks `e.detail === 2`) or click the **✎ pencil** (`onMouseDown` + `preventDefault` to avoid the blur race). `renamingNoteId` holds the id being renamed.
- `renameNoteFile(section, fileId, newTitle)` commits; empty trims to `"Untitled"`.

**Deleting notes:** Each note row (sidebar + note header) has a **✕ / 🗑 Delete** affordance that sets `deletingNote = { section, fileId, title }`, which opens a confirmation modal. `deleteNoteFile(section, fileId)` removes the file from `manuscript.notes[section]` and clears `activeNote` if it was the open one. Hover reveals the rename/delete controls (`.note-file-row:hover .note-file-rename { opacity: 1 }`).

> CDP/preview caveat: the preview harness's `doubleClick` sends two `mousedown`s both with `detail:1` and fires **no** `dblclick`, so it does NOT exercise the `e.detail === 2` path. Real browsers/Electron send `detail:2` on the second click. Verify double-click rename via a synthetic `MouseEvent('mousedown', { detail: 2 })` or trust the real-app behavior.

`renamingStructureId` + `renameValue` (shared) still control inline editing of chapter/scene names in the structure tree.

---

## Prose insights engine (edit mode only)

A read-only analytics layer that surfaces in the right panel and inline in the editor. **Insights compute ONLY in edit-mode drafts** (`draftType === "edit"`) — the SceneEditor is mounted with `enableInsightAnalysis={isEditMode}`. Draft 1 and rewrite drafts don't run it (Draft 1 has Wordsworth instead).

**Top-level engine functions** (pure, near the top of the file):
- `tokenizeWithPos(text)` — word tokens with `{ raw, low, from, to }` positions.
- `analyzeProse(doc, { knownCharacters, registry })` — full ProseMirror-doc analysis returning metric counts **plus** `occ` position spans for inline highlighting. Used live in the editor.
- `proseMetricsFromText(text, nameSet, registry)` — lighter text-only version used by the dashboard rollup.
- `bookInsightRollup(draft, nameSet, registry)` — aggregates metrics across a whole draft for the dashboard.

**Metrics tracked:** sentence-length variety (buckets ≤10 / 11–25 / 26–40 / 41+ words), adverbs (`-ly`), passive voice, dialogue vs. narration %, long sentences, opener variety, **crutch words**, and **character presence**.

**Inline highlighting:** a ProseMirror plugin holds a `DecorationSet`. `SceneEditor` rebuilds decorations when `selectedInsight` (or the selected crutch) changes and dispatches them into the editor. `INSIGHT_COLORS` / `CRUTCH_SEVERITY` define the dot + highlight colors. Clicking a metric row in `InsightsPanel` toggles its highlight in the draft.

**`InsightsPanel({ stats, selected, onSelect, onOpenNote, onCreateNote })`** renders the metric rows + the character-presence list. A character row with a `fileId` renders as a linked name (green dotted underline) + 📖 icon → `onOpenNote(fileId)`; an unlinked detected name shows `+ note` → `onCreateNote(name)`.

### Crutch words

Overused words/phrases. `analyzeCrutchWords(doc, { personalWords, dismissed })` flags (a) the user's **personal crutch words** (`data.settings.personalCrutchWords`, always flagged) and (b) auto-detected repeats (3+ uses), excluding `CRUTCH_STOP_WORDS` (function words etc.) but allowing whitelisted phrases in `CRUTCH_PHRASE_ALLOW`. Toggled with the `⌇ Crutches` toolbar button; managed in the right panel.

---

## Character registry & aliases

Character "presence" counting resolves mentions — including **aliases** and **first-person narration** — to a single canonical character note.

- `buildCharacterRegistry(manuscript)` builds a `Map` of lowercased token → `{ key: "note:"+fileId, name, fileId }`. Sources, by priority: note **title** (3) > declared **aliases** (2) > capitalized words found in note **content** (1). `accept()` rejects function words, 1-char tokens, and label words in `CHAR_LABEL_STOP` (e.g. "role", "age", "alias", "narrator" — note: "narrator" is intentionally NOT a stop word for the narrator feature below). Memoized as `characterRegistry` and threaded into `analyzeProse`.
- `parseAliases(content)` scans note text for lines like `Aliases: Mav, Maverick` / `aka: …` / `also known as …` / `nickname: …` and returns the names. So a note titled **Maverick** with `Aliases: Mav` makes both "Maverick" and "Mav" count under — and deep-link to — that one note.

### The "narrator" alias

If a character note declares the alias **`narrator`** (priority ≥ 2, i.e. as a title or explicit alias), `buildCharacterRegistry` sets `registry.narratorEntry = { key, name, fileId }`. Then both `proseMetricsFromText` and `analyzeProse` route **first-person tokens** (`I`, `I'm`, `I'll`, `I've`, `I'd` — see `isNarratorToken(raw)`) to that character instead of a generic "Narrator" bucket. Result: the character-presence list shows a single linked entry under the character's real name whose count includes all the "I" references, with no separate "Narrator" row. If no note claims the `narrator` alias, first-person tokens fall back to a generic `__narrator` ("Narrator") entry that is not linkable.

---

## Performance rules (typing must stay cheap)

The app runs on an older Intel Mac, and `WritingApp` re-renders on every keystroke. What keeps that cheap:

- **Sidebar tree** (`structureTree`) is a `useMemo` that redraws only when `structureKey` (ids + titles) or its listed UI state changes. If the tree starts showing anything new, add it to the key or the dependency list.
- **`useStableHandler(fn)`** gives memoized UI a function whose identity never changes but which always runs the latest version. Memoized UI must call component functions through these (`onKillScene`, `onHandleSceneSelect`, ...). A direct reference could act on out-of-date text.
- **`OpenerStatsPanel`, `CrutchWordsPanel`, `InsightsPanel`** are wrapped in `memo`. Pass them only stable props: an inline `() => ...` makes them rebuild on every keystroke again (this once cost about 75 ms per letter).
- **Character lookups** are recomputed only when the character notes change.
- **Autosave** waits `SAVE_DELAY_MS` after the last edit, but never longer than `SAVE_MAX_WAIT_MS` during nonstop typing, and saves at once when the window closes. Syncing to the next draft runs just before it, so one pause makes one save.

---

## Scene goals

`SceneGoalsPanel` sits at the top of the right panel in every draft. It holds three editable goals per scene: the MC's overall goal, the MC's goal in this scene, and the author's goal. Rewrite/edit drafts add an "AI's read" column beside them.

- **Shared across drafts:** stored on the manuscript, keyed by scene id (ids are the same in every draft). Don't move them onto the scene object, which is cloned per draft.
- **The AI must never see the author's goals.** `buildSceneGoalPrompt(sceneText)` takes only the scene text. Don't add goals, notes, or other context to it.
- **"Original scene"** = `getOriginalScene()`: the scene's text in the earliest draft before the active one that has any (normally Draft 1).
- **When it calls the API:** once automatically, the first time a scene is opened in a rewrite/edit draft; after that only via "Read again". `sourceHash` detects that the original changed, which shows a note but doesn't re-read by itself.
- A goal the author hasn't filled in stays blank; the AI's read still shows.

---

## Rewrite summaries

`RewriteSummaryBox` is pinned above the editor in rewrite drafts and summarizes the scene's `prevDraftContent`.

- **Written once, then saved** on the rewrite draft's scene (`scene.rewriteSummary`). Opening a scene calls the API only if it has no summary yet; after that only "Regenerate" does. A failed regenerate keeps the old summary.
- `sourceHash` detects that the previous draft changed, which shows a note but doesn't regenerate by itself.
- `saveRewriteSummary()` finds the scene by manuscript, draft and scene id, so a summary that finishes after the author has moved on still lands in the right place.
- `createNextDraft()` deletes the copied `rewriteSummary`, because it described the draft before.
- **Size:** at most 10 lines (`17em` at line-height 1.7), then it scrolls. Collapsed/expanded is one setting for all scenes (`settings.rewriteSummaryCollapsed`) and is remembered.

---

## Scene version snapshots (History)

Each scene keeps a `snapshots[]` array of restorable versions. The toolbar shows `🕘 History (N)`.

- `takeSceneSnapshot(sceneId, { auto, label })` — captures current HTML. Skips empty content and no-op captures (same as last). **Auto** snapshots are throttled by `AUTO_SNAPSHOT_THROTTLE_MS` (5 min) and Scribe takes them automatically as you move between scenes. List is capped at `MAX_SCENE_SNAPSHOTS` — when full, the **oldest auto** snapshot is dropped first (manual ones are kept longer).
- `restoreSceneSnapshot(sceneId, snapId)` — restores a version, but first pushes the **current** text as a `"before restore"` snapshot so a restore is itself undoable; if the scene is open, it pushes the restored HTML into the live TipTap editor via `setContent`.
- `deleteSceneSnapshot(sceneId, snapId)` — removes one. The History modal lists snapshots newest-first.

---

## docx import

`window.scribe.importDocx()` opens a native file dialog and returns the raw bytes. A custom parser in WritingApp.jsx (top of file, `~line 306+`) walks the docx XML: paragraph **style names** + heading **text** detect structure (acts/chapters/scenes), and each `<w:r>` run is converted to inline HTML preserving `<em>`/`<strong>`/`<u>`. Output is HTML content matching the TipTap scene format, with word counts computed and empty scenes guaranteed non-empty.

---

## Styling

All styles are inline objects defined in the `S` constant near the bottom of the component. No CSS files, no CSS-in-JS library, no Tailwind. Color constants at the top of the styles block:

```js
const C = "#1a1917"     // main background (warm dark charcoal)
const CB = "#121110"    // sidebar/panel background
const BORDER = "#2e2c29"
const ACCENT = "#b0a898" // stone/warm grey highlight
const MUTED = "#7a7268"
const DIM = "#5a5550"
const TEXT = "#e8e4dc"
const SUBTEXT = "#9a9288"
const ACTIVE_BG = "#232018"
```

The app is dark-mode only, warm grey/stone colour scheme. No light mode toggle exists.

**Font:** Draft 1 uses Comic Sans (`'Comic Sans MS', 'Comic Sans', cursive`). All other drafts use Georgia serif. The scene editor is now a **TipTap (ProseMirror) `EditorContent`**, styled by the wrapper's font rules rather than the old `S.textarea` function. Notes are still plain `<textarea>`s in Courier New monospace.

**macOS traffic lights:** The window uses `titleBarStyle: 'hiddenInset'` in Electron. The sidebar header has `padding-top: 40px` to push content below the traffic light buttons.

---

## Migration history

The data format has gone through three versions:
- `writersapp_data` (v1): flat notes as strings per section
- `writersapp_data_v2`: notes still flat strings; drafts tracked via `draftOrder` array
- `writersapp_data_v3` (current): notes as arrays of `NoteFile` objects per section

`migrateNotes()` handles upgrading v1/v2 note format to v3 on load. The load effect also backfills missing `draftOrder`, `type`, and `draftType` fields on Draft 1 for manuscripts created before those fields existed.

New fields added after v3 (`killedDarlings`, `goals`, scene `snapshots`, `settings.personalCrutchWords`) are accessed with `|| []` / `|| {}` defaults so existing manuscripts load fine without migration.

**Projects wrapper (post-v3, no key bump):** The top level moved from `{ manuscripts, activeManuscriptId }` to `{ projects[], activeProjectId, settings }`. `migrateLoadedData(saved)` runs on every load: if `saved.projects` is missing, it wraps the legacy `manuscripts` array into a single "My Project". It also runs `migratePerManuscript` on each manuscript and force-sets `activeProjectId = null` so the app launches on the projects page. This was done by normalization rather than a `v4` key bump, so the key is still `writersapp_data_v3`.

**Content format:** legacy plain-text scene/note content is upgraded to HTML lazily via `plainTextToHtml()` (it passes through anything already containing tags), so there's no one-time content migration.

When making genuinely breaking data model changes in the future: bump the storage key to `writersapp_data_v4`, add a migration case, and document it here.

---

## Known limitations / future work ideas

- **No rename for acts** — chapters and scenes can be renamed (double-click); acts cannot yet
- **No delete for acts or manuscripts** — only scenes, chapters, and the latest draft can be deleted
- **No drag-to-reorder for acts** — chapters within an act and scenes within a chapter are draggable; acts are not
- **Propagation is one-step** — edits to Draft 1 flow to Draft 2 only, not Draft 3+
- **`timestamps` object grows unboundedly** in Draft 1 — one entry per character position; could be compressed
- **Single file** — WritingApp.jsx is ~4500 lines (component + many top-level engine helpers). Could be split without changing behavior
- **Insights are edit-mode only** — Draft 1 and rewrite drafts show no prose analytics by design
- **Character registry is heuristic** — alias parsing relies on recognizable label lines ("Aliases:", "aka:", etc.) and capitalized-word detection; obscure phrasings won't be picked up
- **Snapshots are per-scene and capped** (`MAX_SCENE_SNAPSHOTS`) — there's no full-draft/whole-manuscript version history
- **No project-level delete confirmation nuance** — deleting a project removes all its manuscripts
- **No spell check in Draft 1** — `spellCheck={false}` is intentional to reduce friction; edit mode enables it
- **Export exports active draft only** — no UI to export a specific non-active draft (though `exportToDocx(draftKey)` accepts any key)
- **Find & Replace is draft-scoped** — searches the active draft only, not across all drafts or manuscripts
- **No onboarding / first-run flow** — a new user sees a blank manuscript list with no explanation of drafts, Wordsworth, or the 12-hour lock
- **App icon is default Electron icon** — needs a custom icon before shipping as a polished Mac app
- **12-hour lock is bypassable** by retyping — intentional, but could be made stricter
