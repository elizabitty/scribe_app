import { useState, useEffect, useRef, useCallback, useMemo, memo } from "react";
import { useEditor, EditorContent } from "@tiptap/react";
import { Extension } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import Underline from "@tiptap/extension-underline";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, PageBreak,
         AlignmentType } from "docx";
import JSZip from "jszip";

const STORAGE_KEY = "writersapp_data_v3";
const SAVE_DELAY_MS = 700;
const SAVE_MAX_WAIT_MS = 10000;

// Are we running inside Electron?
const IS_ELECTRON = typeof window !== "undefined" && !!window.scribe;
// macOS uses inset traffic-light buttons (close/minimize/zoom) in the top-left.
// When the sidebar is collapsed the toolbar slides under them, so we pad it clear.
const IS_MAC = IS_ELECTRON && window.scribe.platform === "darwin";

const NOTE_SECTION_DEFAULTS = {
  plot: { icon: "🗺", label: "Plot", defaultFiles: [{ title: "Plot Outline", content: "PLOT OUTLINE\n============\n\nPREMISE\n-------\n\n\nTHREE-ACT STRUCTURE\n-------------------\nAct 1 — Setup:\n\nAct 2 — Confrontation:\n\nAct 3 — Resolution:\n\n\nKEY PLOT POINTS\n---------------\n1.\n2.\n3.\n4.\n5.\n\nTHEMES\n------\n\nSUBPLOTS\n--------\n" }] },
  characters: { icon: "👤", label: "Characters", defaultFiles: [{ title: "Character Roster", content: "CHARACTER ROSTER\n================\n\nCHARACTER NAME\n--------------\nRole:\nAge:\nAppearance:\nPersonality:\nMotivation:\nArc:\nRelationships:\nNotes:\n" }] },
  settings: { icon: "🏰", label: "Settings", defaultFiles: [{ title: "World Overview", content: "WORLD & SETTINGS\n================\n\nWORLD OVERVIEW\n--------------\nTime period:\nGenre/tone:\nRules/magic system:\n\nLOCATIONS\n---------\n\n[Location Name]\nDescription:\nSignificance:\nFirst appears:\n" }] },
  misc: { icon: "📝", label: "Misc", defaultFiles: [{ title: "Scratchpad", content: "MISCELLANEOUS NOTES\n===================\n\nIDEAS\n-----\n\n\nRESEARCH NEEDED\n---------------\n\n\nQUESTIONS TO ANSWER\n-------------------\n\n\nSCRATCHPAD\n----------\n" }] },
};

const initialNotes = () =>
  Object.fromEntries(
    Object.entries(NOTE_SECTION_DEFAULTS).map(([key, cfg]) => [
      key,
      cfg.defaultFiles.map((f) => ({ id: `nf_${Date.now()}_${Math.random().toString(36).slice(2)}`, title: f.title, content: f.content })),
    ])
  );

const initialManuscript = (title) => ({
  id: Date.now().toString(),
  title,
  created: Date.now(),
  draftOrder: ["draft1"],
  drafts: {
    draft1: {
      id: "draft1",
      draftNumber: 1,
      label: "Draft 1",
      type: "draft1",
      draftType: "draft1",
      acts: [
        {
          id: "act1",
          title: "Act 1",
          chapters: [
            {
              id: "ch1",
              title: "Chapter 1",
              scenes: [
                { id: "sc1", title: "Scene 1", content: "", wordCount: 0, dailyWords: {}, timestamps: {} },
              ],
            },
          ],
        },
      ],
    },
  },
  activeDraft: "draft1",
  notes: initialNotes(),
});

const WORDSWORTH_MESSAGES = [
  { trigger: 0, messages: ["It looks like you're trying to write a novel! Let me help!", "The cursor is blinking. That's basically the same as writing."] },
  { trigger: 100, messages: ["100 words! Hemingway wrote standing up. You're doing great sitting down!", "You've written more today than most people who 'want to write a novel' ever will!"] },
  { trigger: 300, messages: ["300 words! Did you know Tolkien wrote in longhand? You're already more efficient!", "You're in the zone! Or something approximating a zone!"] },
  { trigger: 500, messages: ["500 words! That's like, half a chapter maybe! Probably! I don't know your chapter lengths!", "FIVE HUNDRED WORDS. I'm going to print this out and put it on my refrigerator."] },
  { trigger: 1000, messages: ["1,000 WORDS! This is NaNoWriMo territory! You are literally a professional author now!", "One thousand words! Stephen King writes 2,000 a day but honestly who's counting. Not me. I'm not counting."] },
  { trigger: 2000, messages: ["2,000 words! I genuinely cannot believe how good you are at this. The words. So many words.", "You should probably drink some water. Also you're amazing and this book will change lives."] },
];
const WORDSWORTH_SUGGESTIONS = [
  "Have you considered making the main character a wizard? Wizards are very popular.",
  "This scene could be improved by adding a mysterious stranger who is also a wizard.",
  "Plot suggestion: everyone thought the butler did it, but it was actually a different butler.",
  "What if there was a prophecy? Prophecies add 30% more gravitas, scientifically.",
  "Consider a chapter from the perspective of a minor background character who becomes inexplicably important.",
  "This would really pop if the next scene took place in a library that was secretly alive.",
  "Have you thought about a subplot involving a map? Maps are very trustworthy.",
  "The pacing might benefit from a scene where characters sit around a fire and talk about their feelings.",
  "Statistical analysis suggests your story needs 17% more dramatic pauses.",
  "What if the villain had a sympathetic backstory involving a misunderstood cheese?",
];

// ── HTML / plain-text helpers ────────────────────────────────────────────────
// Convert legacy plain-text content to HTML for TipTap. Already-HTML is
// passed through unchanged.
function plainTextToHtml(text) {
  if (!text) return "";
  if (/<[a-zA-Z][\s\S]*?>/u.test(text)) return text; // already HTML
  return (
    text.split(/\n\n+/)
      .map((p) => p.trim()).filter(Boolean)
      .map((p) => `<p>${p.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\n/g, "<br>")}</p>`)
      .join("") || ""
  );
}
// Strip HTML tags + entities → plain text (for word count, AI prompts, search)
function htmlToText(html) {
  if (!html) return "";
  return html
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n")
    .replace(/<p[^>]*>/gi, "")
    .replace(/<[^>]+>/g, "")
    .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&nbsp;/g, " ")
    .trim();
}
// Walk a DOM node recursively and collect docx TextRun objects with formatting
function getRunsFromNode(node, fmt = {}) {
  const runs = [];
  if (node.nodeType === 3) {
    if (node.textContent) runs.push(new TextRun({ text: node.textContent, font: "Georgia", size: 24, ...(fmt.bold && { bold: true }), ...(fmt.italic && { italics: true }), ...(fmt.underline && { underline: { type: "single" } }) }));
  } else if (node.nodeName === "BR") {
    runs.push(new TextRun({ break: 1 }));
  } else {
    const f2 = { ...fmt };
    const n = node.nodeName;
    if (n === "STRONG" || n === "B") f2.bold = true;
    if (n === "EM" || n === "I") f2.italic = true;
    if (n === "U") f2.underline = true;
    node.childNodes.forEach((c) => runs.push(...getRunsFromNode(c, f2)));
  }
  return runs;
}
// Replace a text match inside HTML, preserving inline formatting
function replaceTextInHtml(html, matchText, replaceText, occurrenceIdx = 0) {
  const dom = new DOMParser().parseFromString(html, "text/html");
  let found = 0;
  function walk(node) {
    if (node.nodeType === 3) {
      const lower = node.textContent.toLowerCase();
      const idx = lower.indexOf(matchText.toLowerCase());
      if (idx !== -1) {
        if (found === occurrenceIdx) {
          node.textContent = node.textContent.slice(0, idx) + replaceText + node.textContent.slice(idx + matchText.length);
          found++;
          return true;
        }
        found++;
      }
    } else {
      for (const child of node.childNodes) { if (walk(child)) return true; }
    }
    return false;
  }
  walk(dom.body);
  return dom.body.innerHTML;
}
function replaceAllTextInHtml(html, matchText, replaceText) {
  const dom = new DOMParser().parseFromString(html, "text/html");
  const q = matchText.toLowerCase();
  function walk(node) {
    if (node.nodeType === 3) {
      const lower = node.textContent.toLowerCase();
      if (lower.includes(q)) {
        const re = new RegExp(matchText.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi");
        node.textContent = node.textContent.replace(re, replaceText);
      }
    } else { node.childNodes.forEach(walk); }
  }
  walk(dom.body);
  return dom.body.innerHTML;
}

function countPlainWords(t) { return t.trim().split(/\s+/).filter((w) => w.length > 0).length; }
function countWords(text) { return countPlainWords(htmlToText(text)); } // strips HTML if present
function getTodayKey() { const d = new Date(); return `${d.getFullYear()}-${d.getMonth()}-${d.getDate()}`; }
function totalWordsInDraft(draft) { if (!draft) return 0; return draft.acts.reduce((s, a) => s + a.chapters.reduce((s2, c) => s2 + c.scenes.reduce((s3, sc) => s3 + (sc.wordCount || 0), 0), 0), 0); }
// The newest draft that actually contains prose. A freshly-created rewrite draft
// is empty (content is blanked), so dashboards should fall back to the most
// recent draft with words. Returns { key, draft } or null.
function latestDraftWithWords(manuscript) {
  if (!manuscript) return null;
  const order = manuscript.draftOrder || (manuscript.drafts ? Object.keys(manuscript.drafts) : []);
  for (let i = order.length - 1; i >= 0; i--) {
    const d = manuscript.drafts?.[order[i]];
    if (d && totalWordsInDraft(d) > 0) return { key: order[i], draft: d };
  }
  const lastKey = order[order.length - 1];
  return lastKey ? { key: lastKey, draft: manuscript.drafts?.[lastKey] || null } : null;
}
function isOlderThan12Hours(ts) { return Date.now() - ts > 12 * 60 * 60 * 1000; }
function deepClone(obj) { return JSON.parse(JSON.stringify(obj)); }
function uid() { return `id_${Date.now()}_${Math.random().toString(36).slice(2)}`; }
// Scene version-snapshot tuning.
const MAX_SCENE_SNAPSHOTS = 40;          // hard cap per scene (oldest auto dropped first)
const AUTO_SNAPSHOT_THROTTLE_MS = 5 * 60 * 1000; // min gap between automatic snapshots
function relativeTime(ts) {
  const s = Math.floor((Date.now() - ts) / 1000);
  if (s < 45) return "just now";
  const m = Math.floor(s / 60); if (m < 60) return `${m} min ago`;
  const h = Math.floor(m / 60); if (h < 24) return `${h} hr ago`;
  const d = Math.floor(h / 24); if (d < 7) return `${d} day${d === 1 ? "" : "s"} ago`;
  return new Date(ts).toLocaleDateString();
}

// ── Projects layer ─────────────────────────────────────────────────────────────
// Data shape: { projects: [{ id, title, createdAt, manuscripts[], activeManuscriptId }],
//               activeProjectId, settings }
const initialProject = (title) => ({ id: uid(), title: (title || "Untitled Project"), createdAt: Date.now(), manuscripts: [], activeManuscriptId: null });

// Per-manuscript field migrations (drafts/notes), shared by all load paths.
function migratePerManuscript(m) {
  if (!m.draftOrder) m.draftOrder = ["draft1", ...Object.keys(m.drafts).filter((k) => k !== "draft1")];
  if (m.drafts.draft1) { m.drafts.draft1.type = m.drafts.draft1.type || "draft1"; m.drafts.draft1.draftType = m.drafts.draft1.draftType || "draft1"; m.drafts.draft1.draftNumber = 1; }
  m.notes = migrateNotes(m.notes);
  return m;
}

// Normalize any loaded/restored payload into the projects-based shape. Legacy
// data ({ manuscripts, activeManuscriptId }) is wrapped into a single project.
function migrateLoadedData(saved) {
  if (!saved || typeof saved !== "object") return { projects: [], activeProjectId: null, settings: { personalCrutchWords: [] } };
  saved.settings = saved.settings || {};
  saved.settings.personalCrutchWords = saved.settings.personalCrutchWords || [];
  if (!Array.isArray(saved.projects)) {
    const legacy = (saved.manuscripts || []).map(migratePerManuscript);
    saved.projects = legacy.length
      ? [{ id: uid(), title: "My Project", createdAt: Date.now(), manuscripts: legacy, activeManuscriptId: saved.activeManuscriptId || null }]
      : [];
    saved.activeProjectId = null; // launch on the projects page
  } else {
    saved.projects = saved.projects.map((p) => ({ ...p, manuscripts: (p.manuscripts || []).map(migratePerManuscript) }));
  }
  saved.activeProjectId = null; // always launch on the projects page
  delete saved.manuscripts;
  delete saved.activeManuscriptId;
  return saved;
}

function projectTotalWords(project) {
  if (!project) return 0;
  return (project.manuscripts || []).reduce((sum, m) => {
    return sum + totalWordsInDraft(latestDraftWithWords(m)?.draft);
  }, 0);
}

// Per-node word-count breakdown for a draft, used by the dashboard.
function draftStructureStats(draft) {
  const stats = { acts: 0, chapters: 0, scenes: 0, words: 0, actRows: [] };
  if (!draft) return stats;
  for (const a of (draft.acts || [])) {
    stats.acts++;
    let actWords = 0; const chapRows = [];
    for (const c of (a.chapters || [])) {
      stats.chapters++;
      let chapWords = 0; const sceneRows = [];
      for (const sc of (c.scenes || [])) {
        stats.scenes++;
        const w = sc.wordCount || 0;
        chapWords += w;
        sceneRows.push({ id: sc.id, title: sc.title || "Untitled scene", words: w });
      }
      actWords += chapWords;
      chapRows.push({ id: c.id, title: c.title || "Untitled chapter", words: chapWords, scenes: sceneRows });
    }
    stats.words += actWords;
    stats.actRows.push({ id: a.id, title: a.title || "Untitled act", words: actWords, chapters: chapRows });
  }
  return stats;
}

// Aggregate prose insights across every scene of a draft (for the dashboard
// rollup). Returns null when there's no prose to analyze.
function bookInsightRollup(draft, nameSet, registry) {
  if (!draft) return null;
  let totalWords = 0, sentenceCount = 0, adverbCount = 0, passiveCount = 0, dialogueWords = 0;
  const sentLens = [];
  const chars = {};
  for (const a of (draft.acts || []))
    for (const c of (a.chapters || []))
      for (const sc of (c.scenes || [])) {
        const text = htmlToText(sc.content || "");
        if (!text.trim()) continue;
        const m = proseMetricsFromText(text, nameSet, registry);
        totalWords += m.totalWords; sentenceCount += m.sentenceCount;
        adverbCount += m.adverbCount; passiveCount += m.passiveCount; dialogueWords += m.dialogueWords;
        for (const n of m.sentLens) sentLens.push(n);
        for (const k in m.characters) {
          chars[k] = chars[k] || { name: m.characters[k].name, low: k, count: 0, fileId: m.characters[k].fileId };
          chars[k].count += m.characters[k].count;
        }
      }
  if (totalWords === 0) return null;
  const sum = sentLens.reduce((x, y) => x + y, 0);
  const avg = sentLens.length ? sum / sentLens.length : 0;
  const variance = sentLens.length ? sentLens.reduce((x, y) => x + (y - avg) ** 2, 0) / sentLens.length : 0;
  return {
    totalWords, sentenceCount,
    adverbPct: totalWords ? adverbCount / totalWords * 100 : 0, adverbCount,
    passivePct: sentenceCount ? passiveCount / sentenceCount * 100 : 0, passiveCount,
    dialoguePct: totalWords ? dialogueWords / totalWords * 100 : 0, dialogueWords,
    narrationWords: Math.max(0, totalWords - dialogueWords),
    avgSentence: avg, stdevSentence: Math.sqrt(variance),
    characters: Object.values(chars).sort((a, b) => b.count - a.count),
  };
}

// ── DOCX import ───────────────────────────────────────────────────────────────
// Parse a .docx exported from a novel-writing tool into Scribe's
// act → chapter → scene structure, preserving run-level italic/bold/underline
// as inline HTML. Structure is detected by paragraph STYLE name + heading TEXT
// (never heading LEVEL — exporters routinely give "Part" and "Chapter" the same
// level, so the number is unreliable).
function escapeHtml(s) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// One <w:r> run → HTML string with <em>/<strong>/<u> wrappers preserved.
function docxRunToHtml(run) {
  const rPr = run.getElementsByTagName("w:rPr")[0];
  const flagOn = (tag) => {
    if (!rPr) return false;
    const el = rPr.getElementsByTagName(tag)[0];
    if (!el) return false;
    const v = el.getAttribute("w:val");
    return v !== "false" && v !== "0" && v !== "none"; // present (or val="true") = on
  };
  const italic = flagOn("w:i");
  const bold = flagOn("w:b");
  const underline = flagOn("w:u");

  let text = "";
  for (const child of Array.from(run.childNodes)) {
    const name = child.nodeName;
    if (name === "w:t") text += child.textContent || "";
    else if (name === "w:br" || name === "w:cr") text += "\n";
    else if (name === "w:tab") text += "\t";
  }
  if (!text) return "";
  let html = escapeHtml(text).replace(/\n/g, "<br>");
  if (underline) html = `<u>${html}</u>`;
  if (italic) html = `<em>${html}</em>`;
  if (bold) html = `<strong>${html}</strong>`;
  return html;
}

// One <w:p> → { style, text, html }
function docxParagraph(p) {
  const pPr = p.getElementsByTagName("w:pPr")[0];
  let style = "Normal";
  if (pPr) {
    const ps = pPr.getElementsByTagName("w:pStyle")[0];
    if (ps) style = ps.getAttribute("w:val") || "Normal";
  }
  let html = "", text = "";
  for (const r of Array.from(p.getElementsByTagName("w:r"))) {
    html += docxRunToHtml(r);
    for (const t of Array.from(r.getElementsByTagName("w:t"))) text += t.textContent || "";
  }
  return { style, text, html };
}

// Assemble parsed paragraphs into a Scribe manuscript object.
function buildManuscriptFromParagraphs(paras, title) {
  const isHeading = (s) => /^Heading[1-9]$/.test(s) || s === "Title";
  const headingTexts = paras.filter((p) => isHeading(p.style)).map((p) => p.text.trim());
  const hasAct = headingTexts.some((t) => /^act\b/i.test(t));
  const hasPart = headingTexts.some((t) => /^part\b/i.test(t));
  // Acts come from "Act" headings if present, else "Part" headings, else none.
  const actRe = hasAct ? /^act\b/i : (hasPart ? /^part\b/i : null);
  // When both exist, the unused top-level keyword is ignored (e.g. skip "Part 1").
  const skipRe = hasAct && hasPart ? /^part\b/i : null;

  const acts = [];
  let act = null, chap = null, scene = null;
  let aN = 0, cN = 0, sN = 0, idc = 0;
  const nid = (pfx) => `${pfx}_imp_${Date.now()}_${idc++}`;

  const newAct = (t) => { act = { id: nid("act"), title: t, chapters: [] }; acts.push(act); chap = null; scene = null; cN = 0; };
  const ensureAct = () => { if (!act) newAct(`Act ${++aN}`); };
  const newChap = (t) => { ensureAct(); chap = { id: nid("ch"), title: t, scenes: [] }; act.chapters.push(chap); scene = null; sN = 0; };
  const ensureChap = () => { if (!chap) newChap(`Chapter ${++cN}`); };
  const newScene = () => { ensureChap(); scene = { id: nid("sc"), title: `Scene ${++sN}`, _parts: [] }; chap.scenes.push(scene); };

  for (const p of paras) {
    const { style, text, html } = p;
    if (isHeading(style)) {
      const t = text.trim();
      if (!t) continue;
      if (skipRe && skipRe.test(t)) continue;             // ignore e.g. "Part 1"
      if (actRe && actRe.test(t)) { aN++; newAct(t); continue; }
      if (/^chapter\b/i.test(t)) { cN++; newChap(t); continue; }
      if (style === "Title") continue;                    // book title page — skip
      cN++; newChap(t);                                   // unknown heading → chapter
      continue;
    }
    if (style === "SceneBreak") continue;                 // drop ✵ dividers
    if (!text.trim()) continue;                           // empty spacer paragraph (may still carry a <br>)
    if (style === "SceneFirstParagraph" || !scene) newScene();
    scene._parts.push(html);
  }

  // Finalize: join parts → HTML content, compute word counts, guarantee non-empty.
  const blankScene = () => ({ id: nid("sc"), title: "Scene 1", content: "", wordCount: 0, dailyWords: {}, timestamps: {} });
  for (const a of acts) {
    if (a.chapters.length === 0) a.chapters.push({ id: nid("ch"), title: "Chapter 1", scenes: [blankScene()] });
    for (const c of a.chapters) {
      if (c.scenes.length === 0) c.scenes.push(blankScene());
      for (const s of c.scenes) {
        if (s._parts) {
          s.content = s._parts.map((h) => `<p>${h}</p>`).join("");
          delete s._parts;
        }
        s.content = s.content || "";
        s.wordCount = countWords(s.content);
        s.dailyWords = s.dailyWords || {};
        s.timestamps = s.timestamps || {};
      }
    }
  }
  if (acts.length === 0) acts.push({ id: nid("act"), title: "Act 1", chapters: [{ id: nid("ch"), title: "Chapter 1", scenes: [blankScene()] }] });

  let nChap = 0, nScene = 0;
  for (const a of acts) { nChap += a.chapters.length; for (const c of a.chapters) nScene += c.scenes.length; }

  const m = initialManuscript(title);
  m.drafts.draft1.acts = acts;
  m.drafts.draft1.label = "Draft 1 — Imported";
  return { manuscript: m, summary: { acts: acts.length, chapters: nChap, scenes: nScene } };
}

// Unzip a .docx (bytes) and parse it. Returns { manuscript, summary }.
async function parseDocxToManuscript(bytes, fallbackTitle) {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const zip = await JSZip.loadAsync(data);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw new Error("This file isn't a valid .docx (no word/document.xml).");
  const docXml = await docFile.async("string");
  const xdoc = new DOMParser().parseFromString(docXml, "application/xml");
  if (xdoc.getElementsByTagName("parsererror").length) throw new Error("Could not read the document XML.");
  const body = xdoc.getElementsByTagName("w:body")[0] || xdoc.documentElement;
  const paras = Array.from(body.getElementsByTagName("w:p")).map(docxParagraph);

  // Title: prefer the document's own title (docProps/core.xml), else the filename.
  let title = (fallbackTitle || "Imported Manuscript").trim() || "Imported Manuscript";
  const coreFile = zip.file("docProps/core.xml");
  if (coreFile) {
    try {
      const cdoc = new DOMParser().parseFromString(await coreFile.async("string"), "application/xml");
      const t = cdoc.getElementsByTagName("dc:title")[0]?.textContent?.trim();
      if (t) title = t;
    } catch { /* fall back to filename */ }
  }
  return buildManuscriptFromParagraphs(paras, title);
}

// Browser fallback file picker (Electron uses a native dialog via IPC instead).
function pickDocxFile() {
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    let settled = false;
    const done = (v) => { if (!settled) { settled = true; window.removeEventListener("focus", onFocus); resolve(v); } };
    input.onchange = () => done(input.files?.[0] || null);
    // If the user cancels, no change event fires — settle null shortly after refocus.
    const onFocus = () => setTimeout(() => done(null), 600);
    window.addEventListener("focus", onFocus);
    input.click();
  });
}

function forEachScene(draft, fn) {
  for (const act of draft.acts) for (const ch of act.chapters) for (const sc of ch.scenes) fn(sc);
}
function findSceneInDraft(draft, sceneId) {
  for (const act of draft.acts) for (const ch of act.chapters) for (const sc of ch.scenes) if (sc.id === sceneId) return sc;
  return null;
}
function getPrevDraftKey(manuscript, draftKey) {
  const order = manuscript.draftOrder || [];
  const idx = order.indexOf(draftKey);
  return idx <= 0 ? null : order[idx - 1];
}
function getNextDraftKeys(manuscript, draftKey) {
  const order = manuscript.draftOrder || [];
  const idx = order.indexOf(draftKey);
  return idx < 0 ? [] : order.slice(idx + 1);
}

// ── Scene goals ──────────────────────────────────────────────────────────────
// The author's goals live at manuscript level, keyed by scene id
// (manuscript.sceneGoals[sceneId]). Scene ids are identical in every draft, so
// one copy is shared by all of them. The AI's reading is stored separately in
// manuscript.sceneGoalGuesses[sceneId] = { overall, scene, author, sourceHash }.
const SCENE_GOAL_FIELDS = [
  { key: "overall", label: "MC's overall goal", hint: "What the main character wants across the story" },
  { key: "scene", label: "MC's goal in this scene", hint: "What they want right now" },
  { key: "author", label: "My goal as the author", hint: "What this scene needs to do" },
];
const MIN_GOAL_SOURCE_CHARS = 50;
const MIN_SUMMARY_SOURCE_CHARS = 50;
const NO_ITEMS = []; // shared empty list, so "nothing" keeps the same identity between renders

// The "original" of a scene: its text in the earliest draft before `draftKey`
// that has any. Normally Draft 1; later only if the scene was added later.
function getOriginalScene(manuscript, draftKey, sceneId) {
  if (!manuscript || !sceneId) return null;
  for (const k of manuscript.draftOrder || []) {
    if (k === draftKey) break;
    const draft = manuscript.drafts[k];
    const sc = draft && findSceneInDraft(draft, sceneId);
    const text = sc ? htmlToText(sc.content || "") : "";
    if (text) return { text, label: draft.label };
  }
  return null;
}
// Small non-cryptographic hash, used to notice that the original has changed.
function hashText(text) {
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0;
  return `${text.length}:${h.toString(36)}`;
}
// Takes ONLY the scene text. The author's own goals must never be added here:
// the point of the comparison is that the AI hasn't seen them.
function buildSceneGoalPrompt(sceneText) {
  return `You are a perceptive fiction reader. Read the scene below and infer, from the text alone, what its goals appear to be. Describe what the scene actually conveys on the page, not what would be ideal.

Return ONLY a JSON object (no markdown, no preamble) with exactly these string keys:
"overall": the main character's overall goal, the larger thing they seem to want beyond this scene
"scene": the main character's immediate goal within this scene
"author": what the author seems to be trying to accomplish with this scene (for example plot, character, tone, or information for the reader)

Each value is one plain sentence of at most 25 words. If the scene does not make one of them clear, say so in that value instead of inventing an answer.

Scene:

${sceneText}`;
}
function parseSceneGoalGuess(text) {
  const raw = (text || "").match(/\{[\s\S]*\}/)?.[0];
  if (!raw) throw new Error("The AI's answer wasn't readable.");
  const obj = JSON.parse(raw);
  const out = {};
  for (const { key } of SCENE_GOAL_FIELDS) out[key] = typeof obj[key] === "string" ? obj[key].trim() : "";
  if (!Object.values(out).some(Boolean)) throw new Error("The AI's answer was empty.");
  return out;
}

// Migrate old flat notes format → new per-file format
function migrateNotes(notes) {
  if (!notes) return initialNotes();
  const sections = ["plot", "characters", "settings", "misc"];
  const result = {};
  for (const key of sections) {
    if (Array.isArray(notes[key])) {
      result[key] = notes[key];
    } else if (typeof notes[key] === "string") {
      result[key] = [{ id: uid(), title: NOTE_SECTION_DEFAULTS[key].defaultFiles[0].title, content: notes[key] }];
    } else {
      result[key] = NOTE_SECTION_DEFAULTS[key].defaultFiles.map((f) => ({ id: uid(), title: f.title, content: f.content }));
    }
  }
  return result;
}

// ── Sentence opener analysis ──────────────────────────────────────────────────
// Classifies the opener of each sentence into one of 12 categories, used for
// the Draft-Editing highlight overlay + statistics panel.

// Ordered canonical type list (used for the "not used" section)
const OPENER_TYPES = [
  "Pronoun", "Proper Noun", "Common Noun", "Prepositional Phrase",
  "Subordinate Clause", "Gerund", "Participial", "Conjunction",
  "Adverb", "Adjective", "Imperative", "Interjection",
];

// Translucent, saturated tints — readable as a background behind light text on
// the dark editor surface, and used directly for the legend swatches so the two
// stay visually consistent.
const OPENER_COLORS = {
  "Pronoun": "rgba(245,176,40,0.42)",          // amber
  "Proper Noun": "rgba(240,80,80,0.45)",        // red
  "Common Noun": "rgba(235,90,180,0.42)",       // magenta-pink
  "Prepositional Phrase": "rgba(70,150,250,0.45)", // sky blue
  "Subordinate Clause": "rgba(150,100,245,0.48)",  // violet
  "Gerund": "rgba(70,200,90,0.42)",             // green
  "Participial": "rgba(40,200,200,0.42)",       // teal
  "Conjunction": "rgba(220,205,40,0.42)",       // yellow
  "Adverb": "rgba(250,140,50,0.45)",            // orange
  "Adjective": "rgba(200,90,240,0.45)",         // orchid
  "Imperative": "rgba(60,170,230,0.45)",        // azure
  "Interjection": "rgba(250,90,150,0.45)",      // rose
};

const ABBREVIATIONS = new Set(["mr","mrs","ms","dr","prof","sr","jr","st","vs","etc","mt","gen","col","capt","lt","sgt","gov","rev","hon","messrs","mlle","mme","fig","no","vol","pp","inc","ltd","co"]);

const PREP_WORDS = new Set(["in","on","at","by","from","between","behind","beside","beneath","through","without","for","of","with","to","toward","towards","against","along","around","into","onto","upon","across","among","amid","amidst","beyond","during","inside","outside","over","under","underneath","within","throughout","atop","near","off","above","below","past","via","despite","amongst"]);
const SUBORD_WORDS = new Set(["as","when","where","whenever","while","whilst","if","though","although","because","before","after","since","until","till","which","how","why","whether","unless","once","wherever","whereas","who","whoever","whomever","whom"]);
const PRONOUN_WORDS = new Set(["i","my","me","mine","myself","we","our","ours","us","ourselves","he","him","his","himself","she","her","hers","herself","they","them","their","theirs","themselves","it","its","itself","you","your","yours","yourself","yourselves","that"]);
const AUX_WORDS = new Set(["did","do","does","is","are","was","were","am","have","has","will","would","shall","should","can","could","may","might","must"]);
const CONJ_WORDS = new Set(["and","but","or","so","yet","nor","even","instead","besides","only","then","also","plus"]);
const ADVERB_WORDS = new Set(["slowly","finally","quietly","maybe","perhaps","just","suddenly","nearly","almost","now","still","already","somewhere","soon","later","eventually","immediately","often","sometimes","never","always","again","here","there","everywhere","anywhere","nowhere","thus","hence","therefore","meanwhile","otherwise","indeed","certainly","surely","clearly","obviously","simply","merely","barely","hardly","rather","quickly","carefully","gently","silently","softly","loudly","instantly","abruptly","gradually","occasionally","usually","normally","truly","really","actually","honestly","frankly","apparently","evidently","presently","shortly","afterward","afterwards","today","tomorrow","yesterday","tonight"]);
const IMPERATIVE_WORDS = new Set(["let","come","stay","run","look","note","remember","listen","wait","stop","go","take","give","tell","see","watch","consider","imagine","picture","leave","hold","keep","find","get","put","bring","follow","move","turn","open","close","try","say","make","stand","sit","breathe","relax","focus","trust","believe","forget","begin","start","help","please","enough","let's","lets"]);
const INTERJECTION_WORDS = new Set(["oh","yes","no","well","gods","god","fine","good","pig","hush","alas","ah","hey","ok","okay","damn","hell","christ","lord","wow","ugh","huh","hmm","oof","ow","ha","gosh","jesus","nonsense","goodness","heavens","dear","right","sure","nope","yeah","yep","nah","hello","hi","bye","farewell","behold"]);
const DETERMINER_WORDS = new Set(["the","a","an","each","every","one","all","some","this","these","those","any","both","either","neither","another","much","many","few","several","no","most","such"]);
const ADJECTIVE_WORDS = new Set(["pale","soft","cold","warm","dark","bright","quiet","loud","tall","short","old","young","tired","weary","silent","still","calm","fierce","gentle","heavy","light","sharp","dull","empty","full","broken","ruined","golden","silver","crimson","pale","grey","gray","beautiful","ugly","strange","familiar","afraid","alone","ready","sure","certain","aware","unable","eager","reluctant","desperate","exhausted","grateful","furious","anxious","nervous"]);
// Words that end in -ing but are not verbs (so not gerund/participial)
const NON_VERBAL_ING = new Set(["nothing","something","everything","anything","morning","evening","ceiling","thing","king","spring","ring","wing","sibling","darling","herring","offspring","string","everlasting","ongoing","willing","during","being"]);
// Combined function words — excluded when guessing proper nouns from mid-sentence caps
const FUNCTION_WORDS = new Set([...PREP_WORDS, ...SUBORD_WORDS, ...PRONOUN_WORDS, ...AUX_WORDS, ...CONJ_WORDS, ...ADVERB_WORDS, ...DETERMINER_WORDS, ...INTERJECTION_WORDS, "i"]);

const ADJ_SUFFIX = /(ous|ful|less|ive|ical|ic|ish|able|ible|ant|ent|ary)$/;

// Split text into sentences. Splits on . ? ! followed by whitespace/end, but
// not on abbreviations, single-letter initials, or ellipses.
function splitSentences(text) {
  const sentences = [];
  const n = text.length;
  let start = 0, i = 0;
  const pushSentence = (s, e) => { const t = text.slice(s, e); if (t.trim()) sentences.push({ start: s, end: e, text: t }); };
  while (i < n) {
    const ch = text[i];
    if (ch === "." || ch === "?" || ch === "!") {
      if (ch === ".") {
        // Ellipsis run — skip without splitting
        if (text[i + 1] === "." || text[i - 1] === ".") { while (i < n && text[i] === ".") i++; continue; }
        const wordMatch = /([A-Za-z]+)$/.exec(text.slice(start, i));
        if (wordMatch) {
          const w = wordMatch[1];
          if (ABBREVIATIONS.has(w.toLowerCase())) { i++; continue; }
          if (w.length === 1 && /[A-Z]/.test(w)) { i++; continue; } // initial like "J."
        }
      }
      if (text[i + 1] === "…") { i++; continue; }
      let j = i + 1;
      while (j < n && /["'”’)\]]/.test(text[j])) j++;
      if (j >= n || /\s/.test(text[j])) {
        pushSentence(start, j);
        while (j < n && /\s/.test(text[j])) j++;
        start = j; i = j; continue;
      }
    }
    i++;
  }
  if (start < n) pushSentence(start, n);
  return sentences;
}

// Scan full text for words that appear Capitalized in non-sentence-initial
// positions — these are very likely proper nouns.
function buildProperNounSet(fullText) {
  const set = new Set();
  for (const s of splitSentences(fullText)) {
    const words = s.text.match(/[A-Za-z][A-Za-z'’-]*/g) || [];
    words.forEach((w, idx) => {
      if (idx === 0) return; // sentence-initial words are always capitalized
      if (/^[A-Z][a-z'’-]+$/.test(w)) {
        const lower = w.toLowerCase();
        if (!FUNCTION_WORDS.has(lower)) set.add(lower);
      }
    });
  }
  return set;
}

// Classify a single sentence's opener. Returns { type, openerStart, openerEnd }
// where offsets are relative to the sentence string, or null if empty.
function classifyOpener(sentence, properNouns) {
  const leadMatch = /^[\s"'“”‘’«»(\[\-—–]*/.exec(sentence);
  const lead = leadMatch ? leadMatch[0].length : 0;
  const body = sentence.slice(lead);
  if (!body.trim()) return null;

  const tokens = [];
  const re = /\S+/g; let tm;
  while ((tm = re.exec(body)) !== null && tokens.length < 8) {
    tokens.push({ word: tm[0], start: tm.index, end: tm.index + tm[0].length });
  }
  if (!tokens.length) return null;

  const clean = (s) => (s || "").replace(/[^A-Za-z'’-]/g, "").toLowerCase();
  const w1raw = tokens[0].word;
  const w1 = clean(w1raw);
  const w2 = clean(tokens[1]?.word);
  const wordCount = tokens.length;

  // First comma within the opening 6 words → clause/phrase boundary
  const ci = body.indexOf(",");
  const earlyComma = (ci !== -1 && body.slice(0, ci).trim().split(/\s+/).length <= 6) ? ci : -1;

  const make = (type, opts = {}) => {
    let endInBody;
    if (opts.twoWord && tokens[1]) endInBody = tokens[1].end;
    else if (opts.phrase && earlyComma > 0) endInBody = earlyComma;
    else endInBody = tokens[0].end;
    return { type, openerStart: lead, openerEnd: lead + endInBody };
  };

  // 1. Two-word phrase triggers
  if (w1 === "of" && w2 === "course") return make("Prepositional Phrase", { twoWord: true });
  if (w1 === "as" && w2 === "such") return make("Prepositional Phrase", { twoWord: true });
  if (w1 === "no" && w2 === "one") return make("Common Noun", { twoWord: true });
  if (w1 === "was" && w2 === "i") return make("Pronoun", { twoWord: true });
  if (w1 === "even" && w2 === "though") return make("Subordinate Clause", { phrase: true });

  // 2. Gerund vs participial (-ing), or -ed participial
  const endsIng = /ing$/.test(w1) && !NON_VERBAL_ING.has(w1);
  if (endsIng) {
    if (earlyComma > 0) return make("Participial", { phrase: true });
    return make("Gerund");
  }
  if (/ed$/.test(w1) && earlyComma > 0 && wordCount > 2) return make("Participial", { phrase: true });

  // 3. Subordinate / adverbial clause
  if (w1 === "had" && PRONOUN_WORDS.has(w2)) return make("Subordinate Clause", { phrase: true }); // inverted conditional
  if (SUBORD_WORDS.has(w1)) return make("Subordinate Clause", { phrase: true });

  // 4. Conjunction / connector
  if (CONJ_WORDS.has(w1)) return make("Conjunction");

  // 5. Prepositional phrase
  if (PREP_WORDS.has(w1)) return make("Prepositional Phrase", { phrase: true });

  // 6. Pronoun (incl. interrogative auxiliaries)
  if (PRONOUN_WORDS.has(w1) || AUX_WORDS.has(w1)) return make("Pronoun");

  // 7. Adverb (explicit list or -ly)
  if (ADVERB_WORDS.has(w1) || (/ly$/.test(w1) && w1.length > 3 && w1 !== "only" && w1 !== "family")) return make("Adverb");

  // 8. Imperative verbs
  if (IMPERATIVE_WORDS.has(w1)) return make("Imperative");

  // 9. Interjection / fragment (standalone beat)
  const w1FollowedByPunct = /^[A-Za-z'’-]+[,.!?;:]/.test(w1raw) || (tokens.length === 1);
  if (INTERJECTION_WORDS.has(w1) && (wordCount <= 3 || w1FollowedByPunct)) return make("Interjection");

  // 10. Proper noun (seen capitalized mid-sentence elsewhere)
  if (properNouns && properNouns.has(w1)) return make("Proper Noun");

  // 11. Adjective / adjective phrase
  if ((ADJECTIVE_WORDS.has(w1) || ADJ_SUFFIX.test(w1)) && (earlyComma > 0 || wordCount <= 4)) {
    return make("Adjective", { phrase: true });
  }

  // 12. Common noun / noun phrase (determiner-led or fallback)
  return make("Common Noun");
}

// Build text + a char-index → ProseMirror-position map for one block node.
function blockTextWithMap(node, blockPos) {
  let text = "";
  const map = [];
  let offset = blockPos + 1; // content starts one position inside the block
  node.forEach((child) => {
    if (child.isText) {
      const t = child.text;
      for (let k = 0; k < t.length; k++) { text += t[k]; map.push(offset + k); }
      offset += t.length;
    } else {
      text += "\n"; map.push(offset); offset += child.nodeSize; // hardBreak etc.
    }
  });
  return { text, map };
}

// Walk the document, classify every sentence, return ordered list with PM positions.
function analyzeOpeners(doc, properNouns) {
  const sentences = [];
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const { text, map } = blockTextWithMap(node, pos);
    if (text.trim()) {
      for (const s of splitSentences(text)) {
        const cls = classifyOpener(s.text, properNouns);
        if (!cls) continue;
        const a = s.start + cls.openerStart;
        const b = s.start + cls.openerEnd;
        if (a >= map.length) continue;
        const from = map[a];
        const to = (b - 1 < map.length ? map[b - 1] : map[map.length - 1]) + 1;
        if (from == null || to == null || to <= from) continue;
        sentences.push({ type: cls.type, from, to });
      }
    }
    return false; // don't descend — text already handled
  });
  return sentences;
}

// Aggregate counts + detect consecutive clusters (3+). Mutates sentences with
// a `.cluster` count for the ones inside a run.
function computeOpenerStats(sentences) {
  const counts = {};
  for (const s of sentences) counts[s.type] = (counts[s.type] || 0) + 1;
  const clusters = [];
  let i = 0;
  while (i < sentences.length) {
    let j = i + 1;
    while (j < sentences.length && sentences[j].type === sentences[i].type) j++;
    const len = j - i;
    if (len >= 3) {
      // from/to = the first opener span in the run — used as the click target
      clusters.push({ type: sentences[i].type, count: len, from: sentences[i].from, to: sentences[i].to });
      for (let k = i; k < j; k++) sentences[k].cluster = len;
    }
    i = j;
  }
  return { total: sentences.length, counts, clusters };
}

function buildOpenerDecorations(doc, sentences) {
  const decos = sentences.map((s) => {
    const attrs = { style: `background-color:${OPENER_COLORS[s.type] || "#eee"};border-radius:2px;` };
    if (s.cluster) { attrs.class = "opener-cluster"; attrs.title = `${s.cluster} consecutive ${s.type} openers`; }
    return Decoration.inline(s.from, s.to, attrs);
  });
  return DecorationSet.create(doc, decos);
}

// ProseMirror plugin holding the highlight DecorationSet. Updated by dispatching
// a transaction carrying a DecorationSet under `openerHighlightKey`.
const openerHighlightKey = new PluginKey("scribeOpenerHighlight");
const OpenerHighlight = Extension.create({
  name: "scribeOpenerHighlight",
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: openerHighlightKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(openerHighlightKey);
            if (meta !== undefined) return meta; // a DecorationSet (possibly empty)
            return old.map(tr.mapping, tr.doc);
          },
        },
        props: { decorations(state) { return openerHighlightKey.getState(state); } },
      }),
    ];
  },
});

// ── Crutch-word analysis ──────────────────────────────────────────────────────
// Surfaces content words / phrases that repeat above a length-scaled threshold,
// while ignoring grammatical function words that every sentence needs. Coexists
// with the opener overlay (uses a dotted underline rather than a background fill).

// Function words — structural glue we never flag as crutches.
const CRUTCH_STOP_WORDS = new Set([
  // pronouns
  "i","me","my","mine","myself","we","our","ours","us","you","your","yours",
  "he","him","his","himself","she","her","hers","herself","they","them","their","theirs","themselves",
  "it","its","itself","who","whom","whose","which","that","this","these","those",
  // articles / determiners
  "a","an","the","each","every","some","any","no","all","both","either","neither","another","such","one",
  // conjunctions / connectors
  "and","but","or","so","yet","nor","for","although","because","when","while","if","though","as","then",
  "than","until","before","after","since","whether","unless","whereas",
  // prepositions
  "in","on","at","by","to","from","of","with","into","onto","through","between","behind","beside",
  "beneath","above","below","around","against","along","across","toward","towards","without","upon",
  "over","under","about","during","within","among","amid","amidst","throughout","near","off","past","via",
  // common verbs
  "is","are","was","were","be","been","being","am","have","has","had","do","does","did","doing","done",
  "will","would","could","should","may","might","can","shall","must","need","seem","get","got","gotten",
  "make","made","go","goes","went","gone","come","comes","came","say","says","said","know","knows","knew","known",
  "think","thinks","thought","feel","feels","felt","see","sees","saw","seen","look","looks","take","takes","took","taken",
  "keep","keeps","kept","let","lets","put","puts",
  // common adverbs
  "not","just","very","too","also","even","still","already","again","always","never","often","once",
  "now","here","there","how","more","most","only","back","up","down","out","away","where","why",
]);

// Idiomatic function-only bigrams worth surfacing despite containing no content word.
const CRUTCH_PHRASE_ALLOW = new Set([
  "as if","as though","even though","even if","of course","at least","at all","as well",
  "so that","and then","but then","no one","at once","of all","in fact",
]);

// Collapse inflected forms onto a shared stem key so smirk/smirks/smirked/smirking
// all count together. The stem need not be a real word — only consistent.
function undouble(s) { return /([^aeiou])\1$/.test(s) ? s.slice(0, -1) : s; }
function stemWord(w) {
  let s = (w || "").toLowerCase().replace(/^[^a-z]+|[^a-z]+$/g, "");
  if (!s) return "";
  if (s.length > 4 && s.endsWith("ies")) s = s.slice(0, -3) + "y";
  else if (s.length > 4 && s.endsWith("ied")) s = s.slice(0, -3) + "y";
  else if (s.length > 5 && s.endsWith("ing")) s = undouble(s.slice(0, -3));
  else if (s.length > 4 && s.endsWith("edly")) s = undouble(s.slice(0, -4));
  else if (s.length > 4 && s.endsWith("ed")) s = undouble(s.slice(0, -2));
  else if (s.length > 4 && s.endsWith("es")) s = s.slice(0, -2);
  else if (s.length > 3 && s.endsWith("s") && !s.endsWith("ss")) s = s.slice(0, -1);
  if (s.length > 3 && s.endsWith("e")) s = s.slice(0, -1); // smile/smiling/smiled → smil
  return s;
}

function isCrutchStop(stem, raw) { return CRUTCH_STOP_WORDS.has(raw) || CRUTCH_STOP_WORDS.has(stem); }

// Flag threshold scales with document length.
function crutchThreshold(words) {
  if (words < 500) return 3;
  if (words < 1500) return 4;
  if (words < 3000) return 5;
  return 5 + Math.floor((words - 3000) / 1500) + 1; // ~+1 per additional 1500 words
}

// 3+ distinct occurrences inside a window of ~5 sentences → likely intentional.
function crutchClustered(sortedSents) {
  for (let i = 0; i + 2 < sortedSents.length; i++) {
    if (sortedSents[i + 2] - sortedSents[i] <= 4) return true;
  }
  return false;
}

// Tokenize the whole doc into words carrying PM positions + a global sentence index.
function crutchTokenize(doc) {
  const tokens = [];
  let sentBase = 0;
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const { text, map } = blockTextWithMap(node, pos);
    if (!text.trim()) { sentBase += 1; return false; }
    const sents = splitSentences(text);
    const sentIndexAt = (charIdx) => {
      for (let k = 0; k < sents.length; k++) {
        if (charIdx >= sents[k].start && charIdx < sents[k].end) return sentBase + k;
      }
      return sentBase + Math.max(0, sents.length - 1);
    };
    const re = /[A-Za-z][A-Za-z'’-]*/g; let m;
    while ((m = re.exec(text)) !== null) {
      const raw = m[0].toLowerCase().replace(/^['’-]+|['’-]+$/g, "");
      if (!raw) continue;
      const cIdx = m.index;
      const endIdx = m.index + m[0].length - 1;
      const from = map[cIdx];
      if (from == null) continue;
      const to = (endIdx < map.length ? map[endIdx] : map[map.length - 1]) + 1;
      tokens.push({ raw, stem: stemWord(raw), from, to, sent: sentIndexAt(cIdx) });
    }
    sentBase += Math.max(1, sents.length);
    return false;
  });
  return { tokens, totalSentences: Math.max(1, sentBase) };
}

function crutchSurface(surfaces) {
  return [...surfaces.entries()].sort((a, b) => b[1] - a[1])[0][0];
}

// Find every occurrence (by stem sequence) of a personal word/phrase in the token stream.
function crutchFindPersonal(tokens, text) {
  const parts = (text || "").trim().toLowerCase().split(/\s+/).map(stemWord).filter(Boolean);
  if (!parts.length) return { occ: [], sents: new Set(), stemKey: "" };
  const occ = [], sents = new Set();
  if (parts.length === 1) {
    for (const t of tokens) if (t.stem === parts[0]) { occ.push({ from: t.from, to: t.to }); sents.add(t.sent); }
  } else {
    for (let i = 0; i + parts.length <= tokens.length; i++) {
      let ok = true;
      for (let k = 0; k < parts.length; k++) {
        if (tokens[i + k].stem !== parts[k] || (k > 0 && tokens[i + k].sent !== tokens[i].sent)) { ok = false; break; }
      }
      if (ok) { occ.push({ from: tokens[i].from, to: tokens[i + parts.length - 1].to }); sents.add(tokens[i].sent); }
    }
  }
  return { occ, sents, stemKey: parts.join(" ") };
}

// Main analysis. Returns auto-detected + personal flags (each with PM positions).
function analyzeCrutchWords(doc, opts = {}) {
  const personalWords = opts.personalWords || [];
  const dismissed = opts.dismissed || new Set();
  const { tokens, totalSentences } = crutchTokenize(doc);
  const totalWords = tokens.length;
  const threshold = crutchThreshold(totalWords);

  // ── Personal flags (always shown / highlighted, any frequency) ──
  const personalStemKeys = new Set();
  const personalFlags = personalWords.map((pw) => {
    const { occ, sents, stemKey } = crutchFindPersonal(tokens, pw.text);
    if (stemKey) personalStemKeys.add(stemKey);
    return {
      id: "personal:" + pw.id, text: pw.text, stemKey, kind: pw.text.trim().includes(" ") ? "phrase" : "word",
      count: occ.length, sentencePct: (sents.size / totalSentences) * 100,
      severity: "personal", clustered: crutchClustered([...sents].sort((a, b) => a - b)),
      isPersonal: true, occ,
    };
  });

  const mkFlag = (g) => {
    const count = g.occ.length;
    const over = count - threshold;
    return {
      id: g.key, text: crutchSurface(g.surfaces), stemKey: g.stemKey, kind: g.kind,
      count, sentencePct: (g.sents.size / totalSentences) * 100,
      severity: over >= 2 ? "high" : over === 1 ? "medium" : "low",
      clustered: crutchClustered([...g.sents].sort((a, b) => a - b)),
      isPersonal: false, occ: g.occ,
    };
  };

  // ── Single words ──
  const wordGroups = new Map();
  for (const t of tokens) {
    if (t.stem.length < 3 || isCrutchStop(t.stem, t.raw)) continue;
    let g = wordGroups.get(t.stem);
    if (!g) { g = { key: "w:" + t.stem, stemKey: t.stem, kind: "word", surfaces: new Map(), occ: [], sents: new Set() }; wordGroups.set(t.stem, g); }
    g.surfaces.set(t.raw, (g.surfaces.get(t.raw) || 0) + 1);
    g.occ.push({ from: t.from, to: t.to }); g.sents.add(t.sent);
  }

  // ── 2–4 word phrases (within a sentence) ──
  const phraseGroups = new Map();
  for (let n = 2; n <= 4; n++) {
    for (let i = 0; i + n <= tokens.length; i++) {
      const slice = tokens.slice(i, i + n);
      if (slice.some((s) => s.sent !== slice[0].sent)) continue;
      const rawJoin = slice.map((s) => s.raw).join(" ");
      const stemJoin = slice.map((s) => s.stem).join(" ");
      const hasContent = slice.some((s) => !isCrutchStop(s.stem, s.raw) && s.stem.length >= 3);
      if (!hasContent && !(n === 2 && (CRUTCH_PHRASE_ALLOW.has(rawJoin) || CRUTCH_PHRASE_ALLOW.has(stemJoin)))) continue;
      const key = "p" + n + ":" + stemJoin;
      let g = phraseGroups.get(key);
      if (!g) { g = { key, stemKey: stemJoin, kind: "phrase", n, surfaces: new Map(), occ: [], sents: new Set() }; phraseGroups.set(key, g); }
      g.surfaces.set(rawJoin, (g.surfaces.get(rawJoin) || 0) + 1);
      g.occ.push({ from: slice[0].from, to: slice[n - 1].to }); g.sents.add(slice[0].sent);
    }
  }

  // Threshold filter + drop personal-covered + dismissed.
  let wordFlags = [...wordGroups.values()].filter((g) => g.occ.length >= threshold).map(mkFlag);
  let phraseFlags = [...phraseGroups.values()].filter((g) => g.occ.length >= threshold).map(mkFlag);

  // Phrase de-nesting: prefer longer phrases. Drop a shorter phrase that is a
  // word-bounded sub-sequence of an already-kept longer phrase and rarely occurs
  // outside it (its extra count beyond the longer phrase is below threshold).
  const wordSubseq = (longer, shorter) => (" " + longer + " ").includes(" " + shorter + " ");
  const nWords = (s) => s.split(" ").length;
  phraseFlags.sort((a, b) => (nWords(b.stemKey) - nWords(a.stemKey)) || (b.count - a.count));
  const keptPhrases = [];
  for (const f of phraseFlags) {
    const nested = keptPhrases.find((k) => nWords(k.stemKey) > nWords(f.stemKey) && wordSubseq(k.stemKey, f.stemKey));
    if (nested && (f.count - nested.count) < threshold) continue;
    keptPhrases.push(f);
  }
  phraseFlags = keptPhrases;

  const autoFlags = [...wordFlags, ...phraseFlags]
    .filter((f) => !personalStemKeys.has(f.stemKey) && !dismissed.has(f.id))
    .sort((a, b) => b.count - a.count || b.sentencePct - a.sentencePct);

  return { totalWords, totalSentences, threshold, autoFlags, personalFlags };
}

function buildCrutchDecorations(doc, result, selectedId) {
  if (!result) return DecorationSet.empty;
  const decos = [];
  for (const pf of result.personalFlags) {
    for (const o of pf.occ) decos.push(Decoration.inline(o.from, o.to, { class: "crutch-personal", title: `Personal crutch: ${pf.text}` }));
  }
  if (selectedId) {
    const f = [...result.autoFlags, ...result.personalFlags].find((x) => x.id === selectedId);
    if (f && !f.isPersonal) {
      for (const o of f.occ) decos.push(Decoration.inline(o.from, o.to, { class: "crutch-" + f.severity, title: `${f.text} — ${f.count}×` }));
    }
  }
  return DecorationSet.create(doc, decos);
}

const crutchHighlightKey = new PluginKey("scribeCrutchHighlight");
const CrutchHighlight = Extension.create({
  name: "scribeCrutchHighlight",
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: crutchHighlightKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(crutchHighlightKey);
            if (meta !== undefined) return meta;
            return old.map(tr.mapping, tr.doc);
          },
        },
        props: { decorations(state) { return crutchHighlightKey.getState(state); } },
      }),
    ];
  },
});

// ── Prose insights (adverbs, passive, dialogue, sentence length, characters) ──
// A second analytics layer for the Edit view. Shares splitSentences /
// blockTextWithMap / buildProperNounSet with the opener engine. Each metric
// can be toggled to highlight its spans inline via the InsightHighlight plugin.
const INSIGHT_COLORS = { adverb: "#c98fd8", passive: "#d8a85f", dialogue: "#6fb0d8", long: "#d87f7f", character: "#7fd8a0" };

// -ly words that are NOT adverbs (nouns/adjectives), so they aren't counted.
const NON_ADVERB_LY = new Set(["only","family","reply","apply","supply","comply","imply","rely","multiply","ally","rally","tally","folly","belly","jelly","bully","gully","lily","holy","ugly","early","italy","july","assembly","anomaly","butterfly","melancholy","monopoly","homily","dolly","jolly","silly","gravelly","fly","ply","sly","sally","molly","dilly","bellyfly","supply"]);
const BE_VERBS = new Set(["am","is","are","was","were","be","been","being"]);
// Adjectival -ed words that commonly follow "be" but aren't true passives.
const NON_PASSIVE_ED = new Set(["tired","scared","worried","interested","excited","bored","surprised","confused","embarrassed","frightened","pleased","annoyed","amused","exhausted","determined","supposed","used","relaxed","relieved","ashamed","crowded","talented","gifted","aged","wicked","sacred","naked","rugged","wretched","blessed","learned","dignified","experienced","prepared","unexpected","limited","detailed","complicated","concerned","convinced","disappointed","delighted","devoted","involved","married","divorced","educated","qualified","skilled","wounded","armed","unarmed","crooked","ragged","jagged","beloved","accustomed"]);
const IRREGULAR_PARTICIPLES = new Set(["taken","given","seen","known","made","done","said","told","brought","found","held","kept","left","written","broken","spoken","driven","beaten","hidden","chosen","frozen","stolen","torn","worn","born","borne","drawn","thrown","grown","shown","sewn","blown","flown","gone","caught","taught","bought","sought","fought","built","sent","spent","lost","won","met","set","cut","put","hit","hurt","read","led","fed","bled","struck","stuck","swung","hung","bound","ground","wound","bent","lent","meant","dealt","felt","knelt","crept","wept","slept","swept","slain","laid","paid","heard","understood","withheld","forgotten","forbidden","mistaken","overcome","undone","redone","arisen","risen","ridden","bitten","eaten","fallen","forgiven","proven","shaken","sworn","woven"]);
const PASSIVE_SKIP = new Set(["not","never","also","already","then","just","being","quite","rather","very","so","too","still","ever","always","often","sometimes","soon","once","really","truly","barely","hardly","now","gently","suddenly"]);
// Capitalized template labels in the Characters notes that aren't names.
const CHAR_LABEL_STOP = new Set(["role","age","appearance","personality","motivation","arc","relationships","notes","character","roster","name","backstory","goal","conflict","status","alias","title","family","allies","enemies"]);

function tokenizeWithPos(text) {
  const out = []; const re = /[A-Za-z][A-Za-z'’]*/g; let m;
  while ((m = re.exec(text)) !== null) out.push({ raw: m[0], low: m[0].toLowerCase(), from: m.index, to: m.index + m[0].length });
  return out;
}
// First-person pronoun "I" and its contractions (I'm, I'll, I've, I'd) — these
// start with a capital I so they masquerade as proper nouns. They all refer to
// the narrator, so character presence groups them under a single "Narrator".
function isNarratorToken(raw) {
  if (raw === "I") return true;
  if (!/['’]/.test(raw)) return false;
  const letters = raw.toLowerCase().replace(/['’]/g, "");
  return letters === "im" || letters === "ill" || letters === "ive" || letters === "id";
}
function isParticiple(low) {
  if (IRREGULAR_PARTICIPLES.has(low)) return true;
  if (low.length > 4 && /ed$/.test(low) && !NON_PASSIVE_ED.has(low)) return true;
  return false;
}
function findAdverbs(text) {
  const out = [];
  for (const t of tokenizeWithPos(text)) {
    if (t.low.length > 4 && t.low.endsWith("ly") && !NON_ADVERB_LY.has(t.low)) out.push({ from: t.from, to: t.to, word: t.low });
  }
  return out;
}
function findPassive(text) {
  const toks = tokenizeWithPos(text); const out = [];
  for (let i = 0; i < toks.length; i++) {
    if (!BE_VERBS.has(toks[i].low)) continue;
    let j = i + 1, hops = 0;
    while (j < toks.length && hops < 2 && (PASSIVE_SKIP.has(toks[j].low) || (toks[j].low.endsWith("ly") && !NON_ADVERB_LY.has(toks[j].low)))) { j++; hops++; }
    if (j < toks.length && isParticiple(toks[j].low)) { out.push({ from: toks[i].from, to: toks[j].to }); i = j; }
  }
  return out;
}
function findDialogueRanges(text) {
  const ranges = []; let open = false, start = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '"') { if (!open) { open = true; start = i; } else { open = false; ranges.push({ from: start, to: i + 1 }); } }
    else if (c === "“") { open = true; start = i; }
    else if (c === "”") { if (open) { ranges.push({ from: start, to: i + 1 }); open = false; } }
  }
  if (open) ranges.push({ from: start, to: text.length });
  return ranges;
}
function wordsIn(str) { return (str.match(/[A-Za-z0-9'’-]+/g) || []).length; }

// Pull likely character names out of the Characters notes (capitalized,
// non-function, non-template-label words). Returns a Set of lowercased names.
function extractKnownCharacters(manuscript) {
  const set = new Set();
  const files = manuscript?.notes?.characters || [];
  for (const f of files) {
    const text = (f.title || "") + "\n" + (f.content || "");
    for (const w of (text.match(/[A-Z][a-z'’-]{1,}/g) || [])) {
      const low = w.toLowerCase();
      if (low.length > 1 && !FUNCTION_WORDS.has(low) && !CHAR_LABEL_STOP.has(low)) set.add(low);
    }
  }
  return set;
}

// Parse explicit alias declarations from a character note's body. Recognizes
// lines like "Aliases: Mav, Mavvy", "aka Mav", "Nickname - Mav", "Goes by: Mav".
// Returns the list of alias word tokens found (raw, case preserved).
function parseAliases(content) {
  const out = [];
  const re = /^[ \t]*(?:aliases?|alias|aka|a\.k\.a\.?|also known as|nicknames?|nickname|goes by|known as|called)[ \t]*[:\-–—][ \t]*(.+)$/gim;
  let m;
  while ((m = re.exec(content || "")) !== null) {
    for (const part of m[1].split(/[,;/]| or /i)) {
      for (const w of (part.match(/[A-Za-z][A-Za-z'’-]*/g) || [])) out.push(w);
    }
  }
  return out;
}

// Build a registry mapping every name token (lowercased) → the canonical
// Characters note it belongs to: { key, name, fileId }. Title words and declared
// aliases both point at the same note, so "Maverick" and "Mav" aggregate together
// and deep-link to the one note. Priority: title (3) > alias (2) > body mention (1).
function buildCharacterRegistry(manuscript) {
  const files = manuscript?.notes?.characters || [];
  const map = new Map(); // low -> { key, name, fileId, _p }
  const accept = (low) => low.length > 1 && !FUNCTION_WORDS.has(low) && !CHAR_LABEL_STOP.has(low);
  const add = (low, entry, p) => {
    const cur = map.get(low);
    if (!cur || p > cur._p) map.set(low, { ...entry, _p: p });
  };
  for (const f of files) {
    const entry = { key: "note:" + f.id, name: f.title || "Untitled", fileId: f.id };
    for (const w of ((f.title || "").match(/[A-Z][a-z'’-]{1,}/g) || [])) { const low = w.toLowerCase(); if (accept(low)) add(low, entry, 3); }
    for (const w of parseAliases(f.content)) { const low = w.toLowerCase(); if (accept(low)) add(low, entry, 2); }
  }
  // Lowest priority: any capitalized word merely mentioned in a note's body.
  for (const f of files) {
    const entry = { key: "note:" + f.id, name: f.title || "Untitled", fileId: f.id };
    for (const w of ((f.content || "").match(/[A-Z][a-z'’-]{1,}/g) || [])) { const low = w.toLowerCase(); if (accept(low)) add(low, entry, 1); }
  }
  // A character can "own" the first-person narrator by listing "narrator" as an
  // alias (or note title). When they do, "I"/"I'm"/etc. aggregate under that note
  // and link by the character's name instead of a generic "Narrator" entry.
  const narEntry = map.get("narrator");
  map.narratorEntry = (narEntry && narEntry._p >= 2) ? { key: narEntry.key, name: narEntry.name, fileId: narEntry.fileId } : null;
  return map;
}

// Text-only metrics (no positions) — used to roll insights up across a whole book.
function proseMetricsFromText(text, nameSet, registry) {
  const sentences = splitSentences(text);
  const sentLens = sentences.map((s) => wordsIn(s.text));
  const totalWords = wordsIn(text);
  const adverbs = findAdverbs(text);
  const passive = findPassive(text);
  let dialogueWords = 0;
  for (const r of findDialogueRanges(text)) dialogueWords += wordsIn(text.slice(r.from, r.to));
  const characters = {};
  if ((nameSet && nameSet.size) || (registry && registry.size)) {
    for (const t of tokenizeWithPos(text)) {
      if (isNarratorToken(t.raw)) {
        const ne = registry && registry.narratorEntry;
        const key = ne ? ne.key : "__narrator";
        characters[key] = characters[key] || { name: ne ? ne.name : "Narrator", low: key, count: 0, fileId: ne ? ne.fileId : undefined };
        characters[key].count++;
        continue;
      }
      const reg = registry && /^[A-Z]/.test(t.raw) ? registry.get(t.low) : null;
      if (reg) {
        characters[reg.key] = characters[reg.key] || { name: reg.name, low: reg.key, count: 0, fileId: reg.fileId };
        characters[reg.key].count++;
      } else if (nameSet && nameSet.has(t.low)) {
        const cap = t.raw[0].toUpperCase() + t.raw.slice(1);
        characters[t.low] = characters[t.low] || { name: cap, low: t.low, count: 0 };
        characters[t.low].count++;
      }
    }
  }
  return { totalWords, sentenceCount: sentences.length, sentLens, adverbCount: adverbs.length, passiveCount: passive.length, dialogueWords, characters };
}

// Full doc-based analysis with ProseMirror positions for inline highlighting.
function analyzeProse(doc, opts = {}) {
  const knownChars = opts.knownCharacters || new Set();
  const registry = opts.registry || null;
  const fullText = doc.textBetween(0, doc.content.size, "\n", "\n");
  const properNouns = buildProperNounSet(fullText);
  const nameSet = new Set([...properNouns, ...knownChars]);

  const adverbOcc = [], passiveOcc = [], dialogueOcc = [], longOcc = [];
  const charMap = {}, adverbCounts = {};
  let totalWords = 0, sentenceCount = 0, dialogueWords = 0;
  const sentLens = [];

  const mapOff = (map, a, b) => {
    if (a >= map.length) return null;
    const from = map[a];
    const to = (b - 1 < map.length ? map[b - 1] : map[map.length - 1]) + 1;
    if (from == null || to == null || to <= from) return null;
    return { from, to };
  };

  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    const { text, map } = blockTextWithMap(node, pos);
    if (!text.trim()) return false;
    totalWords += wordsIn(text);
    for (const s of splitSentences(text)) {
      const wc = wordsIn(s.text); sentLens.push(wc); sentenceCount++;
      if (wc > 30) { const sp = mapOff(map, s.start, s.end); if (sp) longOcc.push(sp); }
    }
    for (const a of findAdverbs(text)) { const sp = mapOff(map, a.from, a.to); if (sp) { adverbOcc.push(sp); adverbCounts[a.word] = (adverbCounts[a.word] || 0) + 1; } }
    for (const p of findPassive(text)) { const sp = mapOff(map, p.from, p.to); if (sp) passiveOcc.push(sp); }
    for (const r of findDialogueRanges(text)) { dialogueWords += wordsIn(text.slice(r.from, r.to)); const sp = mapOff(map, r.from, r.to); if (sp) dialogueOcc.push(sp); }
    for (const t of tokenizeWithPos(text)) {
      if (isNarratorToken(t.raw)) {
        const ne = registry && registry.narratorEntry;
        const key = ne ? ne.key : "__narrator";
        const e = charMap[key] || (charMap[key] = { name: ne ? ne.name : "Narrator", low: key, count: 0, occ: [], known: true, fileId: ne ? ne.fileId : undefined });
        e.count++; const sp = mapOff(map, t.from, t.to); if (sp) e.occ.push(sp);
        continue;
      }
      const reg = registry && /^[A-Z]/.test(t.raw) ? registry.get(t.low) : null;
      if (reg) {
        const e = charMap[reg.key] || (charMap[reg.key] = { name: reg.name, low: reg.key, count: 0, occ: [], known: true, fileId: reg.fileId });
        e.count++; const sp = mapOff(map, t.from, t.to); if (sp) e.occ.push(sp);
      } else if (nameSet.has(t.low)) {
        const e = charMap[t.low] || (charMap[t.low] = { name: t.raw[0].toUpperCase() + t.raw.slice(1), low: t.low, count: 0, occ: [], known: knownChars.has(t.low) });
        e.count++; const sp = mapOff(map, t.from, t.to); if (sp) e.occ.push(sp);
      }
    }
    return false;
  });

  const sum = sentLens.reduce((a, b) => a + b, 0);
  const avg = sentLens.length ? sum / sentLens.length : 0;
  const variance = sentLens.length ? sentLens.reduce((a, b) => a + (b - avg) ** 2, 0) / sentLens.length : 0;
  const buckets = { short: 0, medium: 0, long: 0, vlong: 0 };
  for (const n of sentLens) { if (n <= 10) buckets.short++; else if (n <= 25) buckets.medium++; else if (n <= 40) buckets.long++; else buckets.vlong++; }

  return {
    totalWords, sentenceCount,
    adverbs: { count: adverbOcc.length, pct: totalWords ? adverbOcc.length / totalWords * 100 : 0, top: Object.entries(adverbCounts).map(([word, count]) => ({ word, count })).sort((a, b) => b.count - a.count), occ: adverbOcc },
    passive: { count: passiveOcc.length, pctSent: sentenceCount ? passiveOcc.length / sentenceCount * 100 : 0, occ: passiveOcc },
    dialogue: { dialogueWords, narrationWords: Math.max(0, totalWords - dialogueWords), pct: totalWords ? dialogueWords / totalWords * 100 : 0, occ: dialogueOcc },
    sentenceLength: { avg, max: sentLens.length ? Math.max(...sentLens) : 0, min: sentLens.length ? Math.min(...sentLens) : 0, stdev: Math.sqrt(variance), buckets, longOcc },
    characters: Object.values(charMap).sort((a, b) => b.count - a.count),
  };
}

// Strip occurrence arrays before handing stats to React state.
function stripInsightStats(r) {
  if (!r) return null;
  return {
    totalWords: r.totalWords, sentenceCount: r.sentenceCount,
    adverbs: { count: r.adverbs.count, pct: r.adverbs.pct, top: r.adverbs.top },
    passive: { count: r.passive.count, pctSent: r.passive.pctSent },
    dialogue: { dialogueWords: r.dialogue.dialogueWords, narrationWords: r.dialogue.narrationWords, pct: r.dialogue.pct },
    sentenceLength: { avg: r.sentenceLength.avg, max: r.sentenceLength.max, min: r.sentenceLength.min, stdev: r.sentenceLength.stdev, buckets: r.sentenceLength.buckets },
    characters: r.characters.map(({ occ, ...c }) => c), // keeps fileId for deep-linking
  };
}

function buildInsightDecorations(doc, result, selected) {
  if (!selected || !result) return DecorationSet.empty;
  let occ = [], cls = "";
  if (selected.mode === "adverbs") { occ = result.adverbs.occ; cls = "insight-adverb"; }
  else if (selected.mode === "passive") { occ = result.passive.occ; cls = "insight-passive"; }
  else if (selected.mode === "dialogue") { occ = result.dialogue.occ; cls = "insight-dialogue"; }
  else if (selected.mode === "long") { occ = result.sentenceLength.longOcc; cls = "insight-long"; }
  else if (selected.mode === "character") { const c = result.characters.find((x) => x.low === selected.name); occ = c ? c.occ : []; cls = "insight-character"; }
  return DecorationSet.create(doc, occ.map((o) => Decoration.inline(o.from, o.to, { class: cls })));
}

const insightHighlightKey = new PluginKey("scribeInsightHighlight");
const InsightHighlight = Extension.create({
  name: "scribeInsightHighlight",
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: insightHighlightKey,
        state: {
          init: () => DecorationSet.empty,
          apply(tr, old) {
            const meta = tr.getMeta(insightHighlightKey);
            if (meta !== undefined) return meta;
            return old.map(tr.mapping, tr.doc);
          },
        },
        props: { decorations(state) { return insightHighlightKey.getState(state); } },
      }),
    ];
  },
});

// ── SceneEditor ───────────────────────────────────────────────────────────────
// Rich-text editor wrapper around TipTap. Handles bold / italic / underline,
// paragraph indentation (via CSS), and exposes the editor instance upward.
function SceneEditor({ sceneId, content, onChange, isDraft1, placeholder, onEditorReady,
                       enableOpenerAnalysis, openerHighlightOn, onOpenerStats, onToggleOpenerHighlight,
                       enableCrutchAnalysis, crutchHighlightOn, selectedCrutchId, personalCrutchWords,
                       dismissedCrutch, onCrutchStats, onToggleCrutchHighlight,
                       enableInsightAnalysis, selectedInsight, knownCharacters, characterRegistry, onInsightStats }) {
  const C_VAL = "#1a1917", BORDER_VAL = "#2e2c29", ACCENT_VAL = "#b0a898",
        MUTED_VAL = "#7a7268", TEXT_VAL = "#ddddf0", DIM_VAL = "#5a5550";

  const editor = useEditor({
    extensions: [
      StarterKit.configure({ heading: false, blockquote: false, codeBlock: false, code: false, horizontalRule: false }),
      Underline,
      OpenerHighlight,
      CrutchHighlight,
      InsightHighlight,
    ],
    content: plainTextToHtml(content),
    onUpdate: ({ editor: e, transaction }) => {
      onChange(e.getHTML(), transaction.getMeta("paste") === true);
    },
    editorProps: {
      attributes: { spellcheck: isDraft1 ? "false" : "true" },
    },
  });

  // Expose editor instance to parent for find/replace & Wordsworth insert
  useEffect(() => { if (editor && onEditorReady) onEditorReady(editor); }, [editor]);

  // Reload content only when the active scene changes (not on every keystroke)
  const prevId = useRef(null);
  useEffect(() => {
    if (!editor) return;
    if (sceneId !== prevId.current) {
      prevId.current = sceneId;
      editor.commands.setContent(plainTextToHtml(content), false);
    }
  }, [sceneId, editor]);

  // ── Debounced sentence-opener analysis ──
  const setDecorations = useCallback((decoSet) => {
    if (!editor) return;
    const tr = editor.state.tr.setMeta(openerHighlightKey, decoSet);
    tr.setMeta("addToHistory", false);
    editor.view.dispatch(tr);
  }, [editor]);

  useEffect(() => {
    if (!editor) return;
    if (!enableOpenerAnalysis) {
      setDecorations(DecorationSet.empty);
      onOpenerStats?.(null);
      return;
    }
    const t = setTimeout(() => {
      const doc = editor.state.doc;
      const fullText = doc.textBetween(0, doc.content.size, "\n", "\n");
      const properNouns = buildProperNounSet(fullText);
      const sentences = analyzeOpeners(doc, properNouns);
      const stats = computeOpenerStats(sentences); // annotates clusters on sentences
      onOpenerStats?.(stats);
      setDecorations(openerHighlightOn ? buildOpenerDecorations(doc, sentences) : DecorationSet.empty);
    }, 500);
    return () => clearTimeout(t);
  }, [content, sceneId, enableOpenerAnalysis, openerHighlightOn, editor, setDecorations, onOpenerStats]);

  // ── Crutch-word analysis ──
  const crutchResultRef = useRef(null);
  const setCrutchDecorations = useCallback((decoSet) => {
    if (!editor) return;
    const tr = editor.state.tr.setMeta(crutchHighlightKey, decoSet);
    tr.setMeta("addToHistory", false);
    editor.view.dispatch(tr);
  }, [editor]);

  const rebuildCrutchDecorations = useCallback(() => {
    if (!editor) return;
    const res = crutchResultRef.current;
    if (!res || !crutchHighlightOn) { setCrutchDecorations(DecorationSet.empty); return; }
    setCrutchDecorations(buildCrutchDecorations(editor.state.doc, res, selectedCrutchId));
  }, [editor, crutchHighlightOn, selectedCrutchId, setCrutchDecorations]);

  // Recompute flags (debounced) when text, scene, personal list, or dismissals change.
  useEffect(() => {
    if (!editor) return;
    if (!enableCrutchAnalysis) {
      crutchResultRef.current = null;
      setCrutchDecorations(DecorationSet.empty);
      onCrutchStats?.(null);
      return;
    }
    const t = setTimeout(() => {
      const res = analyzeCrutchWords(editor.state.doc, { personalWords: personalCrutchWords, dismissed: dismissedCrutch });
      crutchResultRef.current = res;
      onCrutchStats?.({
        totalWords: res.totalWords, threshold: res.threshold,
        autoFlags: res.autoFlags.map(({ occ, ...f }) => f),
        personalFlags: res.personalFlags.map(({ occ, ...f }) => f),
      });
      rebuildCrutchDecorations();
    }, 500);
    return () => clearTimeout(t);
  }, [content, sceneId, enableCrutchAnalysis, personalCrutchWords, dismissedCrutch, editor, onCrutchStats, rebuildCrutchDecorations, setCrutchDecorations]);

  // Re-highlight (and scroll to first occurrence) when the panel selection or toggle changes.
  useEffect(() => {
    rebuildCrutchDecorations();
    if (!editor || !selectedCrutchId || !crutchHighlightOn) return;
    const res = crutchResultRef.current;
    if (!res) return;
    const f = [...res.autoFlags, ...res.personalFlags].find((x) => x.id === selectedCrutchId);
    const o = f?.occ?.[0];
    if (o) {
      const size = editor.state.doc.content.size;
      editor.chain().focus().setTextSelection({ from: Math.min(o.from, size), to: Math.min(o.to, size) }).scrollIntoView().run();
    }
  }, [selectedCrutchId, crutchHighlightOn, rebuildCrutchDecorations, editor]);

  // ── Prose-insight analysis (adverbs / passive / dialogue / sentence length / characters) ──
  const insightResultRef = useRef(null);
  const setInsightDecorations = useCallback((decoSet) => {
    if (!editor) return;
    const tr = editor.state.tr.setMeta(insightHighlightKey, decoSet);
    tr.setMeta("addToHistory", false);
    editor.view.dispatch(tr);
  }, [editor]);

  const rebuildInsightDecorations = useCallback(() => {
    if (!editor) return;
    setInsightDecorations(buildInsightDecorations(editor.state.doc, insightResultRef.current, selectedInsight));
  }, [editor, selectedInsight, setInsightDecorations]);

  // Recompute insight metrics (debounced) when text, scene, or known characters change.
  useEffect(() => {
    if (!editor) return;
    if (!enableInsightAnalysis) {
      insightResultRef.current = null;
      setInsightDecorations(DecorationSet.empty);
      onInsightStats?.(null);
      return;
    }
    const t = setTimeout(() => {
      const res = analyzeProse(editor.state.doc, { knownCharacters, registry: characterRegistry });
      insightResultRef.current = res;
      onInsightStats?.(stripInsightStats(res));
      rebuildInsightDecorations();
    }, 500);
    return () => clearTimeout(t);
  }, [content, sceneId, enableInsightAnalysis, knownCharacters, characterRegistry, editor, onInsightStats, rebuildInsightDecorations, setInsightDecorations]);

  // Re-highlight (and scroll to first occurrence) when the panel selection changes.
  useEffect(() => {
    rebuildInsightDecorations();
    if (!editor || !selectedInsight) return;
    const res = insightResultRef.current;
    if (!res) return;
    let occ = [];
    if (selectedInsight.mode === "adverbs") occ = res.adverbs.occ;
    else if (selectedInsight.mode === "passive") occ = res.passive.occ;
    else if (selectedInsight.mode === "dialogue") occ = res.dialogue.occ;
    else if (selectedInsight.mode === "long") occ = res.sentenceLength.longOcc;
    else if (selectedInsight.mode === "character") occ = res.characters.find((x) => x.low === selectedInsight.name)?.occ || [];
    const o = occ[0];
    if (o) {
      const size = editor.state.doc.content.size;
      editor.chain().focus().setTextSelection({ from: Math.min(o.from, size), to: Math.min(o.to, size) }).scrollIntoView().run();
    }
  }, [selectedInsight, rebuildInsightDecorations, editor]);

  if (!editor) return null;

  const fmtBtn = (fmt, label, title) => {
    const active = editor.isActive(fmt);
    return (
      <button
        title={title}
        onMouseDown={(e) => { e.preventDefault(); editor.chain().focus()[`toggle${fmt.charAt(0).toUpperCase() + fmt.slice(1)}`]().run(); }}
        style={{ background: active ? "#2e2c29" : "transparent", border: `1px solid ${active ? ACCENT_VAL : BORDER_VAL}`, color: active ? TEXT_VAL : MUTED_VAL, borderRadius: 3, width: 26, height: 22, cursor: "pointer", fontSize: 12, display: "inline-flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
        {label}
      </button>
    );
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", flex: 1, overflow: "hidden" }}>
      {/* B / I / U toolbar */}
      <div style={{ display: "flex", gap: 4, paddingBottom: 8, flexShrink: 0, alignItems: "center" }}>
        {fmtBtn("bold",      <strong>B</strong>, "Bold (⌘B)")}
        {fmtBtn("italic",    <em>I</em>,          "Italic (⌘I)")}
        {fmtBtn("underline", <u>U</u>,            "Underline (⌘U)")}
        {enableOpenerAnalysis && (
          <button
            title="Highlight sentence openers by type"
            onMouseDown={(e) => { e.preventDefault(); onToggleOpenerHighlight?.(); }}
            style={{ marginLeft: 8, background: openerHighlightOn ? "#2e2c29" : "transparent", border: `1px solid ${openerHighlightOn ? ACCENT_VAL : BORDER_VAL}`, color: openerHighlightOn ? TEXT_VAL : MUTED_VAL, borderRadius: 3, height: 22, padding: "0 8px", cursor: "pointer", fontSize: 11, display: "inline-flex", alignItems: "center", gap: 5, flexShrink: 0, fontFamily: "inherit" }}>
            <span style={{ fontSize: 12 }}>◧</span> Openers
          </button>
        )}
        {enableCrutchAnalysis && (
          <button
            title="Highlight repeated crutch words & phrases"
            onMouseDown={(e) => { e.preventDefault(); onToggleCrutchHighlight?.(); }}
            style={{ marginLeft: 4, background: crutchHighlightOn ? "#2e2c29" : "transparent", border: `1px solid ${crutchHighlightOn ? ACCENT_VAL : BORDER_VAL}`, color: crutchHighlightOn ? TEXT_VAL : MUTED_VAL, borderRadius: 3, height: 22, padding: "0 8px", cursor: "pointer", fontSize: 11, display: "inline-flex", alignItems: "center", gap: 5, flexShrink: 0, fontFamily: "inherit" }}>
            <span style={{ fontSize: 12 }}>⌇</span> Crutches
          </button>
        )}
      </div>
      {/* Editor area */}
      <div style={{ position: "relative", flex: 1, overflow: "hidden", display: "flex", flexDirection: "column" }}>
        {editor.isEmpty && (
          <div style={{ position: "absolute", top: 0, left: 0, right: 0, color: DIM_VAL, pointerEvents: "none", fontFamily: isDraft1 ? "'Comic Sans MS','Comic Sans',cursive" : "'Georgia',serif", fontSize: 16, lineHeight: 1.8 }}>
            {placeholder}
          </div>
        )}
        <EditorContent editor={editor} className={`scribe-editor scribe-editor-${isDraft1 ? "d1" : "d2"}`} style={{ flex: 1, overflowY: "auto" }} />
      </div>
    </div>
  );
}

// A function whose identity never changes but which always runs the latest version
// of `fn`. Lets memoized UI skip redraws without ever calling a stale handler.
function useStableHandler(fn) {
  const ref = useRef(fn);
  ref.current = fn;
  return useCallback((...args) => ref.current(...args), []);
}

// ── OpenerStatsPanel ──────────────────────────────────────────────────────────
// Right-panel breakdown of sentence-opener types, cluster warnings, and the
// "not used" list (variety prompt).
const OpenerStatsPanel = memo(function OpenerStatsPanel({ stats, highlightOn, onToggle, onClusterClick }) {
  const SUBTEXT = "#9a9288", DIM = "#5a5550", BORDER = "#2e2c29", CB = "#121110", ACCENT = "#b0a898";
  if (!stats) return null;
  const { total, counts, clusters } = stats;
  const used = OPENER_TYPES.filter((t) => counts[t]).sort((a, b) => counts[b] - counts[a]);
  const notUsed = OPENER_TYPES.filter((t) => !counts[t]);

  const Swatch = ({ type }) => (
    <span style={{ width: 11, height: 11, borderRadius: 2, background: OPENER_COLORS[type], display: "inline-block", flexShrink: 0, border: "1px solid rgba(0,0,0,0.25)" }} />
  );

  return (
    <div style={{ marginBottom: 16 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
        <div style={{ fontSize: 13, color: "#c8a870", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.08em" }}>◧ Sentence openers</div>
        <button onClick={onToggle} title={highlightOn ? "Hide highlights" : "Show highlights"}
          style={{ background: "transparent", border: `1px solid ${highlightOn ? ACCENT : BORDER}`, color: highlightOn ? ACCENT : DIM, borderRadius: 3, fontSize: 10, padding: "2px 7px", cursor: "pointer", fontFamily: "inherit", flexShrink: 0 }}>
          {highlightOn ? "on" : "off"}
        </button>
      </div>

      {total === 0 ? (
        <div style={{ fontSize: 13, color: SUBTEXT, fontStyle: "italic" }}>Write a sentence or two and the breakdown will appear here.</div>
      ) : (<>
        <div style={{ fontSize: 12, color: SUBTEXT, marginBottom: 10 }}>{total} sentence{total === 1 ? "" : "s"}</div>

        {/* Cluster warnings — highest-value signal */}
        {clusters.length > 0 && (
          <div style={{ marginBottom: 12 }}>
            {clusters.map((c, i) => {
              const clickable = onClusterClick && c.from != null;
              return (
                <div key={i}
                  onClick={clickable ? () => onClusterClick(c) : undefined}
                  title={clickable ? "Jump to this passage" : undefined}
                  style={{ display: "flex", alignItems: "center", gap: 7, background: "#241c14", border: "1px solid #3a2e1c", borderRadius: 5, padding: "6px 9px", marginBottom: 5, cursor: clickable ? "pointer" : "default" }}>
                  <span style={{ fontSize: 13, flexShrink: 0 }}>⚠</span>
                  <span style={{ fontSize: 12, color: "#d8b98a", lineHeight: 1.4 }}>
                    {c.count} consecutive <Swatch type={c.type} /> <span style={{ color: "#e8d8c0" }}>{c.type}</span> openers
                  </span>
                  {clickable && <span style={{ marginLeft: "auto", fontSize: 12, color: "#8a7355", flexShrink: 0 }}>→</span>}
                </div>
              );
            })}
          </div>
        )}

        {/* Used types */}
        <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
          {used.map((t) => {
            const n = counts[t];
            const pct = ((n / total) * 100).toFixed(1);
            return (
              <div key={t} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <Swatch type={t} />
                <span style={{ fontSize: 12, color: "#d4cdc4", flex: 1, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{t}</span>
                <span style={{ fontSize: 12, color: "#d4cdc4", fontVariantNumeric: "tabular-nums" }}>{n}</span>
                <span style={{ fontSize: 11, color: DIM, width: 42, textAlign: "right", fontVariantNumeric: "tabular-nums" }}>{pct}%</span>
              </div>
            );
          })}
        </div>

        {/* Not used — variety prompt */}
        {notUsed.length > 0 && (
          <div style={{ marginTop: 14, paddingTop: 10, borderTop: `1px solid ${BORDER}` }}>
            <div style={{ fontSize: 10, color: DIM, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>Not used — room to vary</div>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>
              {notUsed.map((t) => (
                <span key={t} style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 11, color: "#6a655e", border: `1px dashed ${BORDER}`, borderRadius: 10, padding: "2px 8px" }}>
                  <span style={{ width: 8, height: 8, borderRadius: 2, background: OPENER_COLORS[t], opacity: 0.4, display: "inline-block" }} />
                  {t}
                </span>
              ))}
            </div>
          </div>
        )}
      </>)}
    </div>
  );
});

// ── CrutchWordsPanel ──────────────────────────────────────────────────────────
// Right-panel list of over-used words/phrases + the writer's personal crutch list.
const CRUTCH_SEVERITY = {
  high:     { dot: "rgba(240,90,90,0.95)",  label: "High" },
  medium:   { dot: "rgba(245,176,40,0.95)", label: "Medium" },
  low:      { dot: "rgba(220,205,40,0.95)", label: "Low" },
  personal: { dot: "rgba(70,160,250,0.95)", label: "Personal" },
};
const CrutchWordsPanel = memo(function CrutchWordsPanel({ stats, highlightOn, onToggle, selectedId, onSelect, onDismiss,
                            personalWords, onAddPersonal, onRemovePersonal, inputValue, onInputChange }) {
  const SUBTEXT = "#9a9288", DIM = "#5a5550", BORDER = "#2e2c29", ACCENT = "#b0a898";
  const autoFlags = stats?.autoFlags || [];
  const personalFlags = stats?.personalFlags || [];

  const Row = ({ f }) => {
    const sev = CRUTCH_SEVERITY[f.severity] || CRUTCH_SEVERITY.low;
    const selected = selectedId === f.id;
    return (
      <div
        onClick={() => onSelect(selected ? null : f.id)}
        title="Highlight all instances in the draft"
        style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 8px", borderRadius: 5, cursor: "pointer",
          background: selected ? "#2a2724" : "transparent", border: `1px solid ${selected ? "#4a463f" : "transparent"}`, marginBottom: 3 }}>
        <span style={{ width: 9, height: 9, borderRadius: "50%", background: sev.dot, flexShrink: 0, boxShadow: `0 0 0 1px rgba(0,0,0,0.3)` }} />
        <div style={{ flex: 1, overflow: "hidden" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
            {f.isPersonal && <span style={{ fontSize: 11, flexShrink: 0 }}>🔖</span>}
            <span style={{ fontSize: 13, color: "#d4cdc4", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.text}</span>
          </div>
          {f.clustered && (
            <div style={{ fontSize: 10, color: "#7fa8d8", marginTop: 1 }}>◇ Clustered — may be intentional</div>
          )}
        </div>
        <div style={{ textAlign: "right", flexShrink: 0 }}>
          <div style={{ fontSize: 12, color: "#d4cdc4", fontVariantNumeric: "tabular-nums" }}>{f.count}×</div>
          <div style={{ fontSize: 10, color: DIM, fontVariantNumeric: "tabular-nums" }}>{f.sentencePct.toFixed(0)}% sent.</div>
        </div>
        {f.isPersonal ? (
          <span title="Remove from personal list" onClick={(e) => { e.stopPropagation(); onRemovePersonal(f.id.replace(/^personal:/, "")); }}
            style={{ fontSize: 12, color: DIM, cursor: "pointer", flexShrink: 0, opacity: 0.6, lineHeight: 1 }}>✕</span>
        ) : (
          <span title="Dismiss — mark as intentional for this session" onClick={(e) => { e.stopPropagation(); onDismiss(f.id); }}
            style={{ fontSize: 12, color: DIM, cursor: "pointer", flexShrink: 0, opacity: 0.5, lineHeight: 1 }}>✕</span>
        )}
      </div>
    );
  };

  return (
    <div style={{ marginBottom: 16 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
        <div style={{ fontSize: 13, color: "#c8a870", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.08em" }}>⌇ Crutch words</div>
        <button onClick={onToggle} title={highlightOn ? "Hide highlights" : "Show highlights"}
          style={{ background: "transparent", border: `1px solid ${highlightOn ? ACCENT : BORDER}`, color: highlightOn ? ACCENT : DIM, borderRadius: 3, fontSize: 10, padding: "2px 7px", cursor: "pointer", fontFamily: "inherit", flexShrink: 0 }}>
          {highlightOn ? "on" : "off"}
        </button>
      </div>

      {/* Personal crutch list */}
      <div style={{ marginBottom: 12 }}>
        <div style={{ fontSize: 10, color: DIM, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>🔖 My crutch words (always flagged)</div>
        <form onSubmit={(e) => { e.preventDefault(); onAddPersonal(inputValue); }} style={{ display: "flex", gap: 5, marginBottom: 6 }}>
          <input value={inputValue} onChange={(e) => onInputChange(e.target.value)}
            placeholder="word or phrase you overuse…"
            style={{ flex: 1, background: "#121110", border: `1px solid ${BORDER}`, borderRadius: 4, color: "#d4cdc4", fontSize: 12, padding: "5px 8px", outline: "none", fontFamily: "inherit" }} />
          <button type="submit"
            style={{ background: "#1a1917", border: `1px solid ${BORDER}`, borderRadius: 4, color: ACCENT, fontSize: 12, padding: "0 10px", cursor: "pointer", fontFamily: "inherit" }}>+</button>
        </form>
        {personalFlags.length > 0
          ? personalFlags.map((f) => <Row key={f.id} f={f} />)
          : <div style={{ fontSize: 12, color: DIM, fontStyle: "italic" }}>None yet. Add words you know you lean on.</div>}
      </div>

      {/* Auto-detected */}
      <div style={{ paddingTop: 10, borderTop: `1px solid ${BORDER}` }}>
        <div style={{ fontSize: 10, color: DIM, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>
          Detected{stats?.threshold ? ` · ${stats.threshold}+ uses` : ""}
        </div>
        {!stats ? (
          <div style={{ fontSize: 13, color: SUBTEXT, fontStyle: "italic" }}>Write a few sentences and repeated words will appear here.</div>
        ) : autoFlags.length === 0 ? (
          <div style={{ fontSize: 13, color: SUBTEXT, fontStyle: "italic" }}>No crutch words detected. Nicely varied.</div>
        ) : (
          autoFlags.map((f) => <Row key={f.id} f={f} />)
        )}
      </div>
    </div>
  );
});

// ── SceneGoalsPanel ──────────────────────────────────────────────────────────
// Draft 1: the author's three goals. Rewrite/edit drafts: the same editable
// goals on the left, the AI's blind reading of the original on the right.
function SceneGoalsPanel({ goals, onChange, compare, guess, originalLabel, stale, loading, message, canRead, onRead }) {
  const SUBTEXT = "#9a9288", BORDER = "#2e2c29", TEXT = "#d4cdc4", GOLD = "#d8b46a", BLUE = "#6a9abf";
  const colHead = { fontSize: 11, textTransform: "uppercase", letterSpacing: "0.08em", flex: 1, minWidth: 0 };
  const box = { flex: 1, minWidth: 0, boxSizing: "border-box", padding: "6px 7px", borderRadius: 4, fontSize: 12.5, lineHeight: 1.45, color: TEXT, fontFamily: "inherit", overflowWrap: "break-word" };
  return (
    <div style={{ marginBottom: 16, paddingBottom: 14, borderBottom: `1px solid ${BORDER}` }}>
      <div style={{ fontSize: 13, color: GOLD, fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 8 }}>◎ Scene goals</div>
      {compare && (
        <div style={{ display: "flex", gap: 6, marginBottom: 6 }}>
          <div style={{ ...colHead, color: GOLD }}>Yours</div>
          <div style={{ ...colHead, color: BLUE }}>AI's read</div>
        </div>
      )}
      {SCENE_GOAL_FIELDS.map(({ key, label, hint }) => (
        <div key={key} style={{ marginBottom: 10 }}>
          <div title={hint} style={{ fontSize: 12, color: SUBTEXT, marginBottom: 4 }}>{label}</div>
          <div style={{ display: "flex", gap: 6, alignItems: "stretch" }}>
            <textarea
              aria-label={label}
              value={goals?.[key] || ""}
              onChange={(e) => onChange(key, e.target.value)}
              placeholder={compare ? "" : hint}
              style={{ ...box, background: "#1a1917", border: "1px solid #3a3830", resize: "none", minHeight: 48, fieldSizing: "content" }}
            />
            {compare && (
              <div style={{ ...box, background: "#151a1f", border: "1px solid #263440", minHeight: 48, opacity: loading ? 0.6 : 1 }}>
                {guess?.[key] || (loading ? "Reading…" : "")}
              </div>
            )}
          </div>
        </div>
      ))}
      {compare && (
        <div style={{ fontSize: 11.5, color: SUBTEXT, lineHeight: 1.5 }}>
          {message || (stale ? `${originalLabel} has changed since this read.` : guess ? `Based only on ${originalLabel}. The AI never sees your goals.` : "")}
          {canRead && !loading && (
            <button onClick={onRead} style={{ background: "transparent", border: "none", padding: 0, marginLeft: 6, color: BLUE, fontSize: 11.5, cursor: "pointer", textDecoration: "underline", fontFamily: "inherit" }}>
              {guess ? "Read again" : "Try again"}
            </button>
          )}
        </div>
      )}
    </div>
  );
}

// ── RewriteSummaryBox ─────────────────────────────────────────────────────────
// Summary of the previous draft's scene, pinned above the editor in rewrite
// drafts. Shows at most 10 lines (then scrolls) and can be collapsed.
const RewriteSummaryBox = memo(function RewriteSummaryBox({ sceneId, sourceLabel, text, loading, message, stale, canGenerate, collapsed, onToggle, onGenerate }) {
  const MUTED = "#6a6560", SUBTEXT = "#9a9288", ACCENT = "#b0a898";
  const linkBtn = { background: "transparent", border: "none", padding: 0, color: "#6a9abf", fontSize: 12, cursor: "pointer", fontFamily: "inherit", flexShrink: 0 };
  return (
    <div style={{ flexShrink: 0, marginBottom: collapsed ? 12 : 20 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: collapsed ? 0 : 6 }}>
        <button onClick={onToggle} aria-expanded={!collapsed} title={collapsed ? "Show summary" : "Hide summary"}
          style={{ background: "transparent", border: "none", padding: "2px 0", margin: 0, color: ACCENT, fontSize: 11, textTransform: "uppercase", letterSpacing: "0.1em", cursor: "pointer", fontFamily: "inherit", textAlign: "left" }}>
          <span style={{ display: "inline-block", width: 16 }}>{collapsed ? "▶" : "▼"}</span>{sourceLabel} summary{collapsed ? "" : " — rewrite from memory below"}
        </button>
        <span style={{ marginLeft: "auto" }} />
        {loading && <span style={{ fontSize: 12, color: SUBTEXT, fontStyle: "italic", flexShrink: 0 }}>{text ? "Regenerating…" : "Writing summary…"}</span>}
        {!loading && canGenerate && (
          <button onClick={onGenerate} style={linkBtn}>{text ? "↻ Regenerate" : "Generate summary"}</button>
        )}
      </div>
      {!collapsed && (
        <div style={{ background: "#1a1917", border: "1px solid #3a3830", borderRadius: 8, padding: "12px 10px 12px 16px", fontSize: 13, lineHeight: 1.7, color: "#d4cdc4" }}>
          {/* 17em = 10 lines at line-height 1.7 */}
          <div key={sceneId} className="rewrite-summary-scroll" tabIndex={0} aria-label="Scene summary" style={{ maxHeight: "17em", overflowY: "auto", paddingRight: 8, outline: "none", opacity: loading && text ? 0.6 : 1 }}>
            {text || <span style={{ color: MUTED, fontStyle: "italic" }}>{loading ? "Writing summary…" : message || "No summary yet."}</span>}
          </div>
          {text && !loading && (message || stale) && (
            <div style={{ marginTop: 8, fontSize: 11.5, color: SUBTEXT }}>{message || `${sourceLabel} has changed since this summary was written.`}</div>
          )}
        </div>
      )}
    </div>
  );
});

// ── InsightsPanel ─────────────────────────────────────────────────────────────
// Right-panel prose analytics: adverbs, passive voice, dialogue ratio,
// sentence-length variety, and character presence. Click a metric to highlight
// its spans inline in the editor.
const InsightsPanel = memo(function InsightsPanel({ stats, selected, onSelect, hasNote, onOpenNote, onCreateNote }) {
  const SUBTEXT = "#9a9288", DIM = "#5a5550", BORDER = "#2e2c29", TEXT = "#d4cdc4";
  const isSel = (mode, name) => selected && selected.mode === mode && (name === undefined || selected.name === name);
  const toggle = (mode, name) => onSelect(isSel(mode, name) ? null : (name === undefined ? { mode } : { mode, name }));

  const MetricRow = ({ mode, dot, label, value, sub, disabled }) => {
    const sel = isSel(mode);
    return (
      <div
        onClick={() => !disabled && toggle(mode)}
        title={disabled ? "" : "Highlight in the draft"}
        style={{ display: "flex", alignItems: "center", gap: 8, padding: "7px 8px", borderRadius: 5,
          cursor: disabled ? "default" : "pointer", opacity: disabled ? 0.5 : 1,
          background: sel ? "#2a2724" : "transparent", border: `1px solid ${sel ? "#4a463f" : "transparent"}`, marginBottom: 3 }}>
        <span style={{ width: 9, height: 9, borderRadius: 2, background: dot, flexShrink: 0, boxShadow: "0 0 0 1px rgba(0,0,0,0.3)" }} />
        <div style={{ flex: 1, overflow: "hidden" }}>
          <span style={{ fontSize: 13, color: TEXT }}>{label}</span>
          {sub && <div style={{ fontSize: 10, color: DIM, marginTop: 1 }}>{sub}</div>}
        </div>
        <div style={{ fontSize: 13, color: TEXT, fontVariantNumeric: "tabular-nums", flexShrink: 0 }}>{value}</div>
      </div>
    );
  };

  if (!stats) {
    return (
      <div style={{ marginBottom: 16 }}>
        <div style={{ fontSize: 13, color: "#9fc97f", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 8 }}>◫ Insights</div>
        <div style={{ fontSize: 13, color: SUBTEXT, fontStyle: "italic" }}>Write a few sentences and prose analytics will appear here.</div>
      </div>
    );
  }

  const sl = stats.sentenceLength;
  const bk = sl.buckets;
  const slMax = Math.max(1, bk.short, bk.medium, bk.long, bk.vlong);
  const bars = [
    { key: "short", label: "≤10", n: bk.short, color: "#7fd8a0" },
    { key: "medium", label: "11–25", n: bk.medium, color: "#6fb0d8" },
    { key: "long", label: "26–40", n: bk.long, color: "#d8a85f" },
    { key: "vlong", label: "41+", n: bk.vlong, color: "#d87f7f" },
  ];

  return (
    <div style={{ marginBottom: 16 }}>
      <div style={{ fontSize: 13, color: "#9fc97f", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 8 }}>◫ Insights</div>
      <div style={{ fontSize: 11, color: DIM, marginBottom: 8 }}>{stats.totalWords.toLocaleString()} words · {stats.sentenceCount} sentences</div>

      <MetricRow mode="adverbs" dot={INSIGHT_COLORS.adverb} label="Adverbs (-ly)"
        value={`${stats.adverbs.count}`} sub={`${stats.adverbs.pct.toFixed(1)}% of words${stats.adverbs.top?.[0] ? ` · top: ${stats.adverbs.top[0].word}` : ""}`}
        disabled={stats.adverbs.count === 0} />
      <MetricRow mode="passive" dot={INSIGHT_COLORS.passive} label="Passive voice"
        value={`${stats.passive.count}`} sub={`${stats.passive.pctSent.toFixed(0)}% of sentences`}
        disabled={stats.passive.count === 0} />
      <MetricRow mode="dialogue" dot={INSIGHT_COLORS.dialogue} label="Dialogue"
        value={`${stats.dialogue.pct.toFixed(0)}%`} sub={`${stats.dialogue.dialogueWords.toLocaleString()} dialogue · ${stats.dialogue.narrationWords.toLocaleString()} narration`}
        disabled={stats.dialogue.dialogueWords === 0} />

      {/* Sentence length variety */}
      <div style={{ padding: "8px 8px 4px", marginTop: 4, borderTop: `1px solid ${BORDER}` }}>
        <div style={{ display: "flex", alignItems: "baseline", justifyContent: "space-between", marginBottom: 6 }}>
          <span style={{ fontSize: 13, color: TEXT }}>Sentence length</span>
          <span style={{ fontSize: 11, color: DIM, fontVariantNumeric: "tabular-nums" }}>avg {sl.avg.toFixed(1)} · σ {sl.stdev.toFixed(1)}</span>
        </div>
        <div style={{ display: "flex", alignItems: "flex-end", gap: 5, height: 40, marginBottom: 4 }}>
          {bars.map((b) => (
            <div key={b.key} title={`${b.n} sentence${b.n === 1 ? "" : "s"}`} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 3 }}>
              <div style={{ width: "100%", height: Math.round((b.n / slMax) * 30) + 2, background: b.color, borderRadius: "2px 2px 0 0", opacity: b.n ? 0.85 : 0.25 }} />
              <span style={{ fontSize: 9, color: DIM }}>{b.label}</span>
            </div>
          ))}
        </div>
        <div
          onClick={() => bk.long + bk.vlong > 0 && toggle("long")}
          style={{ fontSize: 11, color: isSel("long") ? "#d87f7f" : SUBTEXT, cursor: bk.long + bk.vlong > 0 ? "pointer" : "default", marginTop: 4 }}>
          {bk.long + bk.vlong > 0 ? `▸ Highlight ${bk.long + bk.vlong} long sentence${bk.long + bk.vlong === 1 ? "" : "s"} (30+ words)` : "No overly long sentences"}
        </div>
      </div>

      {/* Character presence */}
      <div style={{ padding: "8px 8px 0", marginTop: 4, borderTop: `1px solid ${BORDER}` }}>
        <div style={{ fontSize: 10, color: DIM, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>Character presence</div>
        {stats.characters.length === 0 ? (
          <div style={{ fontSize: 12, color: SUBTEXT, fontStyle: "italic" }}>No named characters detected. Add names in Characters notes.</div>
        ) : (
          stats.characters.slice(0, 12).map((c) => {
            const sel = isSel("character", c.low);
            const isNarrator = c.low === "__narrator";
            const linked = !isNarrator && !!c.fileId;
            return (
              <div key={c.low} onClick={() => toggle("character", c.low)} title="Highlight mentions in the draft"
                style={{ display: "flex", alignItems: "center", gap: 8, padding: "5px 8px", borderRadius: 5, cursor: "pointer",
                  background: sel ? "#2a2724" : "transparent", border: `1px solid ${sel ? "#4a463f" : "transparent"}`, marginBottom: 2 }}>
                <span style={{ width: 9, height: 9, borderRadius: "50%", background: INSIGHT_COLORS.character, flexShrink: 0, opacity: c.known ? 1 : 0.5 }} />
                <span style={{ flex: 1, fontSize: 13, color: TEXT, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                  {linked ? (
                    <span onClick={(e) => { e.stopPropagation(); onOpenNote?.(c.fileId); }} title={`Open ${c.name}'s note`}
                      style={{ color: "#9fc97f", textDecorationLine: "underline", textDecorationStyle: "dotted", textUnderlineOffset: 2, cursor: "pointer" }}>{c.name}</span>
                  ) : c.name}
                  {!c.known && !isNarrator && <span style={{ fontSize: 10, color: DIM }}> · proper noun</span>}
                </span>
                {!isNarrator && (linked ? (
                  <span onClick={(e) => { e.stopPropagation(); onOpenNote?.(c.fileId); }} title={`Open ${c.name}'s note`}
                    style={{ fontSize: 12, flexShrink: 0, cursor: "pointer", opacity: 0.8 }}>📖</span>
                ) : (
                  <span onClick={(e) => { e.stopPropagation(); onCreateNote?.(c.name); }} title={`Create a note for ${c.name}`}
                    style={{ fontSize: 11, flexShrink: 0, cursor: "pointer", color: DIM }}>+ note</span>
                ))}
                <span style={{ fontSize: 12, color: TEXT, fontVariantNumeric: "tabular-nums", minWidth: 26, textAlign: "right" }}>{c.count}×</span>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
});

// Inline rename field that reliably grabs focus + selects its text on mount.
// Used where the rename is triggered by a button that unmounts itself (which
// makes React's `autoFocus` race with the browser restoring focus post-click).
function RenameInput({ initial, onCommit, onCancel, style }) {
  const ref = useRef(null);
  const [val, setVal] = useState(initial ?? "");
  const valRef = useRef(val);
  valRef.current = val;
  const doneRef = useRef(false);
  const commit = () => { if (doneRef.current) return; doneRef.current = true; onCommit((valRef.current ?? "").trim() || "Untitled"); };
  const cancel = () => { if (doneRef.current) return; doneRef.current = true; onCancel?.(); };
  useEffect(() => {
    // Best-effort focus + select. Don't rely on it sticking — the input stays
    // mounted either way, so the rename never silently disappears.
    const focus = () => { const el = ref.current; if (el) { el.focus(); el.select(); } };
    focus();
    const raf = requestAnimationFrame(focus);
    // Commit when the user genuinely clicks elsewhere. Attached after a beat so the
    // opening click / double-click that created this field doesn't immediately fire it.
    const onDocDown = (e) => { if (ref.current && !ref.current.contains(e.target)) commit(); };
    const t = setTimeout(() => document.addEventListener("mousedown", onDocDown, true), 60);
    return () => { cancelAnimationFrame(raf); clearTimeout(t); document.removeEventListener("mousedown", onDocDown, true); };
  }, []);
  return (
    <input
      ref={ref}
      value={val}
      onChange={(e) => setVal(e.target.value)}
      onKeyDown={(e) => {
        if (e.key === "Enter") { e.preventDefault(); commit(); }
        else if (e.key === "Escape") { e.preventDefault(); cancel(); }
        e.stopPropagation();
      }}
      onClick={(e) => e.stopPropagation()}
      onMouseDown={(e) => e.stopPropagation()}
      style={style}
    />
  );
}

export default function WritingApp() {
  const [data, setData] = useState({ projects: [], activeProjectId: null, settings: { personalCrutchWords: [] } });
  const [dataLoaded, setDataLoaded] = useState(false);

  const [activeSceneId, setActiveSceneId] = useState(null);
  // activeNote: { section: "plot"|"characters"|"settings"|"misc", fileId: string } | null
  const [activeNote, setActiveNote] = useState(null);
  const [activeKilledDarlingId, setActiveKilledDarlingId] = useState(null);
  const [activeStructureView, setActiveStructureView] = useState(null); // { type: "act"|"chapter", actId, chapterId? }
  const [sidebarExpanded, setSidebarExpanded] = useState({});
  const [noteSectionExpanded, setNoteSectionExpanded] = useState({ plot: true, characters: true, settings: true, misc: true });
  const [showNewManuscript, setShowNewManuscript] = useState(false);
  const [newManuscriptTitle, setNewManuscriptTitle] = useState("");
  const [showNewProject, setShowNewProject] = useState(false);
  const [newProjectTitle, setNewProjectTitle] = useState("");
  const [showDeleteProjectId, setShowDeleteProjectId] = useState(null);
  const [dashboardManuscriptId, setDashboardManuscriptId] = useState(null); // selected book on the dashboard
  const [editingProjectTitle, setEditingProjectTitle] = useState(false);
  const [projectTitleDraft, setProjectTitleDraft] = useState("");
  const [importing, setImporting] = useState(false);
  const [importMessage, setImportMessage] = useState("");
  const [showNewDraftModal, setShowNewDraftModal] = useState(false);
  const [showDeleteDraftModal, setShowDeleteDraftModal] = useState(false);
  const [newDraftType, setNewDraftType] = useState("edit");
  const [wordsWorthMessage, setWordsWorthMessage] = useState("It looks like you're trying to write a novel! Let me help!");
  const [wordsWorthShaking, setWordsWorthShaking] = useState(false);
  const [wordsWorthWriting, setWordsWorthWriting] = useState(false); // streaming in progress
  const [wordsWorthDraft, setWordsWorthDraft] = useState(""); // streamed text preview
  const [wordsWorthDraftMode, setWordsWorthDraftMode] = useState(null); // "sentence_finish"|"sentence"|"paragraph"
  const [aiLoading, setAiLoading] = useState(false);
  const [aiSuggestions, setAiSuggestions] = useState([]);
  const [summaryStatus, setSummaryStatus] = useState({}); // `${draftKey}:${sceneId}` -> { loading } | { error }
  const [goalReadStatus, setGoalReadStatus] = useState({}); // sceneId -> { loading } | { error }
  // sentence-opener analysis (Draft-Editing view)
  const [openerHighlightOn, setOpenerHighlightOn] = useState(true);
  const [openerStats, setOpenerStats] = useState(null);
  // crutch-word analysis (Draft-Editing view)
  const [crutchHighlightOn, setCrutchHighlightOn] = useState(true);
  const [crutchStats, setCrutchStats] = useState(null);
  const [selectedCrutchId, setSelectedCrutchId] = useState(null);
  const [dismissedCrutch, setDismissedCrutch] = useState(() => new Set()); // session-only, by flag id
  const [crutchInput, setCrutchInput] = useState("");
  // prose-insight analysis (Draft-Editing view)
  const [insightStats, setInsightStats] = useState(null);
  const [selectedInsight, setSelectedInsight] = useState(null); // { mode, name? } | null
  // backup restore (Electron only)
  const [showBackupsModal, setShowBackupsModal] = useState(false);
  const [backupList, setBackupList] = useState([]);
  const [backupLoading, setBackupLoading] = useState(false);
  const [restoringBackup, setRestoringBackup] = useState(null); // fileName currently restoring
  const [wordsToday, setWordsToday] = useState(0);
  const [renamingNoteId, setRenamingNoteId] = useState(null);
  const [deletingNote, setDeletingNote] = useState(null); // { section, fileId, title }
  const [renamingStructureId, setRenamingStructureId] = useState(null);
  const [renameValue, setRenameValue] = useState("");
  // panel visibility
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [rightPanelOpen, setRightPanelOpen] = useState(true);
  // Electron / API key / online
  const [apiKey, setApiKey] = useState("");
  const [showApiKeyModal, setShowApiKeyModal] = useState(false);
  const [apiKeySaving, setApiKeySaving] = useState(false);
  const [apiKeyInput, setApiKeyInput] = useState("");
  const [isOnline, setIsOnline] = useState(navigator.onLine);
  const [exportingDraft, setExportingDraft] = useState(false);

  const editorRef = useRef(null);        // kept for compat; TipTap instance lives in tiptapEditorRef
  const tiptapEditorRef = useRef(null);  // TipTap editor instance (set by SceneEditor)
  const saveTimer = useRef(null);
  // drag-and-drop
  const dragItemRef = useRef(null);
  const dragOverItemRef = useRef(null);
  const [dragOverId, setDragOverId] = useState(null);
  // find & replace
  const findInputRef = useRef(null);
  const pendingSelectRef = useRef(null);
  const saveStatusTimerRef = useRef(null);
  const saveDebounceRef = useRef(null);   // debounces the actual disk/localStorage write
  const firstUnsavedAtRef = useRef(null);  // when the oldest unsaved change was made
  const pendingDataRef = useRef(null);     // latest un-persisted data (flushed on close)
  const [saveStatus, setSaveStatus] = useState("saved"); // "saved" | "saving"
  const [showGoalsModal, setShowGoalsModal] = useState(false);
  const [goalsForm, setGoalsForm] = useState({ enabled: false, manuscriptTarget: "", dailyTarget: "" });
  const [showFind, setShowFind] = useState(false);
  const [showReplaceRow, setShowReplaceRow] = useState(false);
  const [findQuery, setFindQuery] = useState("");
  const [replaceQuery, setReplaceQuery] = useState("");
  const [findMatchIndex, setFindMatchIndex] = useState(0);
  const [showHistory, setShowHistory] = useState(false); // scene version-history modal
  const isPasting = useRef(false);

  const activeProject = (data.projects || []).find((p) => p.id === data.activeProjectId) || null;
  const manuscripts = activeProject?.manuscripts || [];
  const activeManuscriptId = activeProject?.activeManuscriptId || null;
  const activeManuscript = manuscripts.find((m) => m.id === activeManuscriptId);
  // Both depend only on the character notes, not on the prose being typed.
  const characterNotes = activeManuscript?.notes?.characters;
  const knownCharacters = useMemo(() => extractKnownCharacters(activeManuscript), [characterNotes]);
  const characterRegistry = useMemo(() => buildCharacterRegistry(activeManuscript), [characterNotes]);
  const activeDraft = activeManuscript?.drafts[activeManuscript?.activeDraft];
  const activeScene = activeManuscript && activeSceneId ? findSceneInDraft(activeDraft, activeSceneId) : null;
  const isDraft1 = activeDraft?.type === "draft1";
  const isEditMode = activeDraft?.draftType === "edit";
  const isRewriteMode = activeDraft?.draftType === "rewrite";
  const isLatestDraft = activeManuscript
    ? activeManuscript.activeDraft === activeManuscript.draftOrder[activeManuscript.draftOrder.length - 1]
    : false;
  const totalWords = activeDraft?.acts.reduce(
    (s, a) => s + a.chapters.reduce((s2, c) => s2 + c.scenes.reduce((s3, sc) => s3 + (sc.wordCount || 0), 0), 0), 0) || 0;
  const prevDraftKey = activeManuscript ? getPrevDraftKey(activeManuscript, activeManuscript.activeDraft) : null;
  const prevDraft = prevDraftKey ? activeManuscript?.drafts[prevDraftKey] : null;
  // Scene goals: shared across drafts; the AI comparison only exists after Draft 1.
  const compareGoals = !!activeScene && !isDraft1;
  const originalScene = useMemo(
    () => (compareGoals ? getOriginalScene(activeManuscript, activeManuscript.activeDraft, activeSceneId) : null),
    [compareGoals, activeManuscript?.drafts, activeManuscript?.activeDraft, activeSceneId]
  );
  const originalHash = useMemo(() => (originalScene ? hashText(originalScene.text) : null), [originalScene]);
  const canReadGoals = !!originalScene && originalScene.text.length >= MIN_GOAL_SOURCE_CHARS && isOnline && (!IS_ELECTRON || !!apiKey);
  const activeGoalGuess = activeManuscript?.sceneGoalGuesses?.[activeSceneId] || null;
  const activeGoalStatus = goalReadStatus[activeSceneId] || null;
  // Rewrite summary: saved on the rewrite draft's scene as { text, sourceHash }.
  const summarySource = isRewriteMode ? activeScene?.prevDraftContent || "" : "";
  const summarySourceText = useMemo(() => htmlToText(summarySource).trim(), [summarySource]);
  const summarySourceHash = useMemo(() => hashText(summarySourceText), [summarySourceText]);
  const savedSummary = (isRewriteMode && activeScene?.rewriteSummary) || null;
  const activeSummaryStatus = summaryStatus[`${activeManuscript?.activeDraft}:${activeSceneId}`] || null;
  const canSummarize = isRewriteMode && !!activeScene && summarySourceText.length >= MIN_SUMMARY_SOURCE_CHARS && isOnline && (!IS_ELECTRON || !!apiKey);
  const summaryCollapsed = !!data.settings?.rewriteSummaryCollapsed;
  const activeNoteFile = activeNote && activeManuscript
    ? (activeManuscript.notes[activeNote.section] || []).find((f) => f.id === activeNote.fileId)
    : null;
  const isNotesView = !!activeNote;
  const killedDarlings = activeManuscript?.killedDarlings || [];
  const personalCrutchWords = data.settings?.personalCrutchWords || NO_ITEMS;
  const activeKilledDarling = killedDarlings.find((k) => k.id === activeKilledDarlingId) || null;
  const isKydView = !!activeKilledDarling;
  const isStructureView = !!activeStructureView;
  // ── Goal derived values ──
  const goalsEnabled = activeManuscript?.goals?.enabled || false;
  const latestDraftKey = activeManuscript?.draftOrder?.[activeManuscript.draftOrder.length - 1];
  const latestDraft = latestDraftKey ? activeManuscript?.drafts[latestDraftKey] : null;
  const latestDraftWords = totalWordsInDraft(latestDraft);
  const manuscriptGoalTarget = (() => {
    if (!goalsEnabled || !activeManuscript?.goals?.manuscriptTarget) return null;
    const goal = activeManuscript.goals.manuscriptTarget;
    const sourceKey = latestDraft?.sourceDraftKey;
    const sourceDraft = sourceKey ? activeManuscript?.drafts[sourceKey] : null;
    return sourceDraft ? Math.max(goal, totalWordsInDraft(sourceDraft)) : goal;
  })();
  const dailyGoalTarget = goalsEnabled ? (activeManuscript?.goals?.dailyTarget || null) : null;
  const todayGoalWords = activeManuscript?.goals?.dailyProgress?.[getTodayKey()] || 0;

  const findMatches = useMemo(() => {
    if (!findQuery.trim() || !activeDraft) return [];
    const q = findQuery.toLowerCase();
    const results = [];
    for (const act of activeDraft.acts) {
      for (const ch of act.chapters) {
        for (const sc of ch.scenes) {
          // Search the plain-text version so HTML tags don't interfere
          const text = htmlToText(sc.content || "").toLowerCase();
          let i = 0, occ = 0;
          while ((i = text.indexOf(q, i)) !== -1) {
            results.push({ sceneId: sc.id, actId: act.id, chapterId: ch.id, start: i, end: i + findQuery.length, occurrenceInScene: occ });
            i += findQuery.length; occ++;
          }
        }
      }
    }
    return results;
  }, [findQuery, activeDraft]);

  // ── Inject TipTap / structure-view CSS once ──
  useEffect(() => {
    if (document.getElementById("scribe-editor-styles")) return;
    const s = document.createElement("style");
    s.id = "scribe-editor-styles";
    s.textContent = `
      .scribe-editor { overflow-y: auto; cursor: text; flex: 1; }
      .scribe-editor .ProseMirror { outline: none; min-height: 100%; padding: 0; }
      .scribe-editor .ProseMirror p { margin: 0; line-height: 1.8; }
      .scribe-editor .ProseMirror p + p { text-indent: 2em; }
      .scribe-editor-d1 .ProseMirror { font-family: 'Comic Sans MS','Comic Sans',cursive; font-size: 16px; color: #ddddf0; }
      .scribe-editor-d2 .ProseMirror { font-family: 'Georgia',serif; font-size: 16px; color: #ddddf0; }
      .scribe-structure-html p { margin: 0; line-height: 1.8; }
      .scribe-structure-html p + p { text-indent: 2em; }
      .opener-cluster { border-bottom: 2px dotted rgba(255,255,255,0.6); cursor: help; }
      .crutch-high { border-bottom: 2px dotted rgba(240,90,90,0.95); background: rgba(240,80,80,0.10); border-radius: 1px; }
      .crutch-medium { border-bottom: 2px dotted rgba(245,176,40,0.95); background: rgba(245,176,40,0.10); border-radius: 1px; }
      .crutch-low { border-bottom: 2px dotted rgba(220,205,40,0.95); background: rgba(220,205,40,0.08); border-radius: 1px; }
      .crutch-personal { border-bottom: 2px dotted rgba(70,160,250,0.95); background: rgba(70,150,250,0.12); border-radius: 1px; }
      .insight-adverb { background: rgba(201,143,216,0.22); border-bottom: 2px solid rgba(201,143,216,0.9); border-radius: 1px; }
      .insight-passive { background: rgba(216,168,95,0.22); border-bottom: 2px solid rgba(216,168,95,0.9); border-radius: 1px; }
      .insight-dialogue { background: rgba(111,176,216,0.20); border-radius: 1px; }
      .insight-long { background: rgba(216,127,127,0.16); border-bottom: 2px solid rgba(216,127,127,0.8); border-radius: 1px; }
      .insight-character { background: rgba(127,216,160,0.24); border-bottom: 2px solid rgba(127,216,160,0.9); border-radius: 1px; }
    `;
    document.head.appendChild(s);
  }, []);

  // Auto-dismiss the import toast
  useEffect(() => {
    if (!importMessage) return;
    const t = setTimeout(() => setImportMessage(""), 5000);
    return () => clearTimeout(t);
  }, [importMessage]);

  // ── Load data on mount ──
  useEffect(() => {
    async function load() {
      if (IS_ELECTRON) {
        const saved = await window.scribe.loadData();
        if (saved) setData(migrateLoadedData(saved));
        // Load API key
        const key = await window.scribe.getApiKey();
        if (key) setApiKey(key);
      } else {
        // Browser / Claude.ai: use localStorage
        try {
          const saved = localStorage.getItem(STORAGE_KEY);
          if (saved) setData(migrateLoadedData(JSON.parse(saved)));
        } catch {}
      }
      setDataLoaded(true);
    }
    load();
  }, []);

  // ── Find & Replace effects ──
  useEffect(() => {
    function onKey(e) {
      if ((e.metaKey || e.ctrlKey) && e.key === "f") { e.preventDefault(); setShowFind(true); }
      if (e.key === "Escape" && showFind) setShowFind(false);
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [showFind]);
  useEffect(() => { if (showFind) setTimeout(() => findInputRef.current?.focus(), 30); }, [showFind]);
  useEffect(() => { setFindMatchIndex(0); }, [findQuery]);

  // ── Menu bar → renderer bridge (Electron only) ──
  useEffect(() => {
    if (!IS_ELECTRON) return;
    window.scribe.onMenuFind(() => setShowFind(true));
    window.scribe.onMenuExport(() => {
      if (activeManuscript?.activeDraft) exportToDocx(activeManuscript.activeDraft);
    });
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (pendingSelectRef.current && tiptapEditorRef.current) {
      const { query, occurrenceInScene } = pendingSelectRef.current;
      pendingSelectRef.current = null;
      requestAnimationFrame(() => {
        const ed = tiptapEditorRef.current;
        if (!ed || !query) return;
        // Walk ProseMirror doc to find the Nth occurrence of the query text
        const q = query.toLowerCase();
        let found = 0, from = null, to = null;
        ed.state.doc.nodesBetween(0, ed.state.doc.content.size, (node, pos) => {
          if (from !== null) return false;
          if (node.isText) {
            let i = 0;
            const t = node.text.toLowerCase();
            while ((i = t.indexOf(q, i)) !== -1) {
              if (found === (occurrenceInScene ?? 0)) { from = pos + i; to = pos + i + query.length; return false; }
              found++; i += q.length;
            }
          }
        });
        if (from !== null) ed.chain().focus().setTextSelection({ from, to }).run();
        else ed.commands.focus();
      });
    }
  }, [activeSceneId]);

  // ── Save data whenever it changes (after initial load) ──
  // Saving writes the whole library file, so changes are grouped into one write
  // SAVE_DELAY_MS after the last edit. SAVE_MAX_WAIT_MS caps that wait, so a long
  // stretch of nonstop typing still gets saved. Closing the window saves at once.
  function writeDataNow(d) {
    if (IS_ELECTRON) { window.scribe.saveData(d); } else { localStorage.setItem(STORAGE_KEY, JSON.stringify(d)); }
  }
  useEffect(() => {
    if (!dataLoaded) return;
    pendingDataRef.current = data;
    setSaveStatus("saving");
    if (saveDebounceRef.current) clearTimeout(saveDebounceRef.current);
    const now = Date.now();
    if (firstUnsavedAtRef.current == null) firstUnsavedAtRef.current = now;
    const delay = Math.min(SAVE_DELAY_MS, Math.max(0, firstUnsavedAtRef.current + SAVE_MAX_WAIT_MS - now));
    saveDebounceRef.current = setTimeout(() => {
      saveDebounceRef.current = null;
      firstUnsavedAtRef.current = null;
      writeDataNow(pendingDataRef.current);
      pendingDataRef.current = null;
      if (saveStatusTimerRef.current) clearTimeout(saveStatusTimerRef.current);
      saveStatusTimerRef.current = setTimeout(() => setSaveStatus("saved"), 300);
    }, delay);
  }, [data, dataLoaded]);

  // Flush any pending debounced save when the window is closing or unmounts.
  useEffect(() => {
    const flush = () => {
      if (!saveDebounceRef.current) return;
      clearTimeout(saveDebounceRef.current);
      saveDebounceRef.current = null;
      if (pendingDataRef.current != null) { writeDataNow(pendingDataRef.current); pendingDataRef.current = null; }
    };
    window.addEventListener("beforeunload", flush);
    return () => { flush(); window.removeEventListener("beforeunload", flush); };
  }, []);

  // ── Online/offline detection ──
  useEffect(() => {
    const on = () => setIsOnline(true);
    const off = () => setIsOnline(false);
    window.addEventListener("online", on);
    window.addEventListener("offline", off);
    return () => { window.removeEventListener("online", on); window.removeEventListener("offline", off); };
  }, []);
  useEffect(() => {
    if (activeManuscript && activeSceneId && activeDraft) {
      const scene = findSceneInDraft(activeDraft, activeSceneId);
      if (scene) setWordsToday(scene.dailyWords?.[getTodayKey()] || 0);
    }
  }, [activeSceneId, activeManuscript?.activeDraft]);

  // Back-compat shim: manuscript-level mutators keep their flat
  // { ...prev, manuscripts, activeManuscriptId } shape. We expose a "view" of the
  // active project under those keys and splice the reducer's result back in.
  function setProjData(reducer) {
    setData((prev) => {
      const proj = (prev.projects || []).find((p) => p.id === prev.activeProjectId);
      if (!proj) return prev;
      const view = { ...prev, manuscripts: proj.manuscripts, activeManuscriptId: proj.activeManuscriptId ?? null };
      const next = reducer(view);
      if (!next || next === view) return prev;
      const { manuscripts: nm, activeManuscriptId: nam, projects: _p, activeProjectId: _ap, ...restTop } = next;
      return {
        ...prev,
        ...restTop, // carries through settings etc. if the reducer changed them
        projects: prev.projects.map((p) => p.id !== prev.activeProjectId ? p : {
          ...p,
          manuscripts: nm !== undefined ? nm : p.manuscripts,
          activeManuscriptId: nam !== undefined ? nam : p.activeManuscriptId,
        }),
      };
    });
  }

  // ── scene helpers ──
  // Immutable update of a single scene using structural sharing: instead of
  // deep-cloning the entire active draft on every keystroke, we shallow-copy only
  // the act → chapter → scene path to the edited scene and reuse every other
  // reference. Behaviour is identical (scene ids are unique within a draft, and
  // all callers assign fresh nested objects rather than mutating shared ones).
  function updateSceneInActiveDraft(manuscriptId, sceneId, updater) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== manuscriptId) return m;
        const draftKey = m.activeDraft;
        const draft = m.drafts[draftKey];
        if (!draft) return m;
        let touched = false;
        const acts = draft.acts.map((act) => {
          let actTouched = false;
          const chapters = act.chapters.map((ch) => {
            let chTouched = false;
            const scenes = ch.scenes.map((sc) => {
              if (sc.id !== sceneId) return sc;
              const copy = { ...sc };
              updater(copy);
              chTouched = actTouched = touched = true;
              return copy;
            });
            return chTouched ? { ...ch, scenes } : ch;
          });
          return actTouched ? { ...act, chapters } : act;
        });
        if (!touched) return m;
        return { ...m, drafts: { ...m.drafts, [draftKey]: { ...draft, acts } } };
      }),
    }));
  }

  // ── scene version snapshots ──
  // Capture the current text of a scene as a restorable version. `auto` snapshots
  // are throttled and deduped so background captures don't pile up.
  function takeSceneSnapshot(sceneId, { auto = false, label = null } = {}) {
    if (!activeManuscript || !sceneId) return;
    updateSceneInActiveDraft(activeManuscript.id, sceneId, (sc) => {
      const content = sc.content || "";
      if (!content.trim()) return;
      const snaps = sc.snapshots ? [...sc.snapshots] : [];
      const last = snaps[snaps.length - 1];
      if (last && last.content === content) return; // nothing changed
      if (auto && last && last.auto && (Date.now() - last.createdAt) < AUTO_SNAPSHOT_THROTTLE_MS) return; // throttle
      snaps.push({ id: uid(), content, wordCount: sc.wordCount != null ? sc.wordCount : countWords(content), createdAt: Date.now(), auto: !!auto, label });
      while (snaps.length > MAX_SCENE_SNAPSHOTS) {
        const i = snaps.findIndex((s) => s.auto); // drop oldest auto first, else oldest
        snaps.splice(i >= 0 ? i : 0, 1);
      }
      sc.snapshots = snaps;
    });
  }

  function restoreSceneSnapshot(sceneId, snapId) {
    if (!activeManuscript || !sceneId) return;
    const scene = findSceneInDraft(activeDraft, sceneId);
    const snap = scene?.snapshots?.find((s) => s.id === snapId);
    if (!snap) return;
    updateSceneInActiveDraft(activeManuscript.id, sceneId, (sc) => {
      const snaps = sc.snapshots ? [...sc.snapshots] : [];
      const cur = sc.content || "";
      const last = snaps[snaps.length - 1];
      // Safety: preserve current text so a restore is itself undoable.
      if (cur.trim() && (!last || last.content !== cur)) {
        snaps.push({ id: uid(), content: cur, wordCount: sc.wordCount != null ? sc.wordCount : countWords(cur), createdAt: Date.now(), auto: true, label: "before restore" });
      }
      sc.content = snap.content;
      sc.wordCount = snap.wordCount != null ? snap.wordCount : countWords(snap.content);
      sc.snapshots = snaps;
    });
    // Reflect the restored text in the live editor if this scene is open.
    if (sceneId === activeSceneId && tiptapEditorRef.current) {
      tiptapEditorRef.current.commands.setContent(plainTextToHtml(snap.content), false);
    }
  }

  function deleteSceneSnapshot(sceneId, snapId) {
    if (!activeManuscript || !sceneId) return;
    updateSceneInActiveDraft(activeManuscript.id, sceneId, (sc) => {
      sc.snapshots = (sc.snapshots || []).filter((s) => s.id !== snapId);
    });
  }

  function propagateToNextDraft(manuscriptId, fromDraftKey, sceneId, newContent) {
    setProjData((prev) => {
      const m = prev.manuscripts.find((x) => x.id === manuscriptId);
      if (!m) return prev;
      const nextKeys = getNextDraftKeys(m, fromDraftKey);
      if (nextKeys.length === 0) return prev;
      const nextKey = nextKeys[0];
      const next = m.drafts[nextKey];
      if (!findSceneInDraft(next, sceneId)) return prev;
      const d = { ...next, acts: next.acts.map((a) => ({ ...a, chapters: a.chapters.map((c) => !c.scenes.some((sc) => sc.id === sceneId) ? c : {
        ...c, scenes: c.scenes.map((sc) => sc.id !== sceneId ? sc : { ...sc, prevDraftContent: newContent, ...(next.draftType === "edit" ? { content: newContent } : {}) }),
      }) })) };
      const newDrafts = { ...m.drafts, [nextKey]: d };
      return { ...prev, manuscripts: prev.manuscripts.map((man) => man.id !== manuscriptId ? man : { ...man, drafts: newDrafts }) };
    });
  }

  // ── 12-hour lock ──
  function getProtectedSegments(content, timestamps) {
    const segments = []; let start = null;
    for (let i = 0; i < content.length; i++) {
      const locked = timestamps[i] && isOlderThan12Hours(timestamps[i]);
      if (locked && start === null) start = i;
      if (!locked && start !== null) { segments.push([start, i]); start = null; }
    }
    if (start !== null) segments.push([start, content.length]);
    return segments;
  }
  function canDelete(oldContent, newContent, protectedSegments) {
    if (protectedSegments.length === 0) return true;
    for (const [s, e] of protectedSegments) { if (!newContent.includes(oldContent.slice(s, e))) return false; }
    return true;
  }

  // ── editor ──
  // isPasteFlag comes from TipTap's transaction metadata (true when user pastes)
  function handleContentChange(newContent, isPasteFlag = false) {
    if (!activeManuscript || !activeSceneId || !activeDraft) return;
    const oldScene = findSceneInDraft(activeDraft, activeSceneId);
    if (!oldScene) return;
    const oldContent = oldScene.content || "";

    // Deletion-lock: compare plain-text lengths (HTML tags shouldn't count)
    const oldText = htmlToText(oldContent);
    const newText = htmlToText(newContent);
    if (isDraft1 && !isPasteFlag && !isPasting.current && newText.length < oldText.length) {
      const segments = getProtectedSegments(oldText, oldScene.timestamps || {});
      if (!canDelete(oldText, newText, segments)) {
        // Revert via TipTap
        if (tiptapEditorRef.current) {
          tiptapEditorRef.current.commands.setContent(plainTextToHtml(oldContent), false);
        }
        setWordsWorthShaking(true);
        setWordsWorthMessage("Hey! That was written more than 12 hours ago. Draft 1's job is to KEEP GOING, not look back! (I'm watching you 👀)");
        setTimeout(() => setWordsWorthShaking(false), 500);
        return;
      }
    }
    isPasting.current = false;

    const today = getTodayKey();
    const oldWords = oldScene.dailyWords?.[today] || 0;
    // Reuse the plain text from above; stripping HTML walks the whole scene.
    const newWordCount = countPlainWords(newText);
    const oldWordCount = countPlainWords(oldText);
    const wordDelta = newWordCount - oldWordCount;
    const newDailyWords = Math.max(0, oldWords + wordDelta);

    updateSceneInActiveDraft(activeManuscript.id, activeSceneId, (sc) => {
      const now = Date.now();
      const ts = { ...(sc.timestamps || {}) };
      // Track timestamps on text chars (use plain-text version for index fidelity)
      if (newText.length > oldText.length) for (let i = oldText.length; i < newText.length; i++) ts[i] = now;
      sc.content = newContent;
      sc.wordCount = newWordCount;
      sc.dailyWords = { ...(sc.dailyWords || {}), [today]: newDailyWords };
      sc.timestamps = ts;
    });
    // Accumulate goal daily words — only positive deltas, never decreases
    if (wordDelta > 0) {
      setProjData((prev) => ({
        ...prev,
        manuscripts: prev.manuscripts.map((m) => {
          if (m.id !== activeManuscript.id) return m;
          const dp = m.goals?.dailyProgress || {};
          return { ...m, goals: { ...(m.goals || {}), dailyProgress: { ...dp, [today]: (dp[today] || 0) + wordDelta } } };
        }),
      }));
    }

    setWordsToday(newDailyWords);
    for (const t of [100, 300, 500, 1000, 2000]) {
      if (newDailyWords >= t && oldWords < t) {
        const tier = WORDSWORTH_MESSAGES.find((x) => x.trigger === t);
        if (tier) { const msgs = tier.messages; setWordsWorthMessage(msgs[Math.floor(Math.random() * msgs.length)]); setWordsWorthShaking(true); setTimeout(() => setWordsWorthShaking(false), 600); }
      }
    }
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(() => propagateToNextDraft(activeManuscript.id, activeManuscript.activeDraft, activeSceneId, newContent), 600); // before the autosave below, so one pause = one save
  }

  // ── AI ──
  async function loadAiSuggestions(rawContent) {
    const content = htmlToText(rawContent); // strip HTML before sending to AI
    if (!content || content.trim().length < 50) { setAiSuggestions([{ type: "info", text: "Write a bit more and I'll offer editing suggestions!" }]); return; }
    if (!isOnline) { setAiSuggestions([{ type: "info", text: "You're offline. Edit suggestions need an internet connection." }]); return; }
    setAiLoading(true); setAiSuggestions([]);
    try {
      // Analyze the WHOLE scene (never a truncated prefix, or issues in the back
      // half are never seen), and scale the suggestion budget with scene length.
      const sceneText = content.slice(0, 40000); // generous safety cap (~10k words)
      const words = sceneText.trim().split(/\s+/).filter(Boolean).length;
      const maxSuggestions = Math.min(12, Math.max(5, Math.round(words / 250)));
      const payload = {
        model: "claude-haiku-4-5",
        max_tokens: 2000,
        messages: [{ role: "user", content: `You are a careful, encouraging fiction editor. Analyze this ENTIRE scene draft, from the first line to the last, and provide specific, actionable suggestions drawn from across the whole scene (not just the opening). Return ONLY a JSON array (no markdown, no preamble) of objects with: type ("spelling"|"grammar"|"punctuation"|"flow"), original (exact text), suggestion (replacement), explanation (brief). Max ${maxSuggestions}. Scene:\n\n${sceneText}` }],
      };
      let text;
      if (IS_ELECTRON) {
        const d = await window.scribe.apiChat(payload);
        text = d.content?.find((c) => c.type === "text")?.text || "[]";
      } else {
        const resp = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) });
        const d = await resp.json();
        text = d.content?.find((c) => c.type === "text")?.text || "[]";
      }
      setAiSuggestions(JSON.parse(text.replace(/```json|```/g, "").trim()));
    } catch { setAiSuggestions([{ type: "info", text: "Couldn't load suggestions right now. Your writing is probably perfect already." }]); }
    setAiLoading(false);
  }

  function updateSceneGoal(sceneId, key, value) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => m.id !== activeManuscript.id ? m : {
        ...m, sceneGoals: { ...(m.sceneGoals || {}), [sceneId]: { ...(m.sceneGoals?.[sceneId] || {}), [key]: value } },
      }),
    }));
  }

  // Ask the AI what the original scene's goals seem to be. Saved with the book so
  // reopening the scene, or opening it in another draft, doesn't call the API again.
  async function readSceneGoals(manuscriptId, sceneId, original) {
    setGoalReadStatus((s) => ({ ...s, [sceneId]: { loading: true } }));
    try {
      const payload = {
        model: "claude-haiku-4-5",
        max_tokens: 600,
        messages: [{ role: "user", content: buildSceneGoalPrompt(original.text.slice(0, 200000)) }],
      };
      let d;
      if (IS_ELECTRON) {
        d = await window.scribe.apiChat(payload);
      } else {
        const resp = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) });
        d = await resp.json();
        if (!resp.ok) throw new Error(d?.error?.message || `API ${resp.status}`);
      }
      const guess = { ...parseSceneGoalGuess(d.content?.find((c) => c.type === "text")?.text), sourceHash: hashText(original.text) };
      setProjData((prev) => ({
        ...prev,
        manuscripts: prev.manuscripts.map((m) => m.id !== manuscriptId ? m : {
          ...m, sceneGoalGuesses: { ...(m.sceneGoalGuesses || {}), [sceneId]: guess },
        }),
      }));
      setGoalReadStatus((s) => ({ ...s, [sceneId]: null }));
    } catch (err) {
      setGoalReadStatus((s) => ({ ...s, [sceneId]: { error: err?.message || String(err) } }));
    }
  }

  // First time a scene is opened in a rewrite/edit draft, read it automatically.
  // After that (or after an error) it only re-reads when asked.
  useEffect(() => {
    if (!compareGoals || !canReadGoals || activeGoalGuess || activeGoalStatus) return;
    readSceneGoals(activeManuscript.id, activeSceneId, originalScene);
  }, [compareGoals, canReadGoals, activeGoalGuess, activeGoalStatus, activeSceneId]);

  function sceneGoalMessage() {
    if (activeGoalStatus?.loading) return "";
    if (activeGoalStatus?.error) return `Couldn't read this scene: ${activeGoalStatus.error}`;
    if (activeGoalGuess) return "";
    if (!originalScene) return "No earlier version of this scene to read.";
    if (originalScene.text.length < MIN_GOAL_SOURCE_CHARS) return `The ${originalScene.label} version is too short to read.`;
    if (!isOnline) return "You're offline. The AI's read needs an internet connection.";
    if (IS_ELECTRON && !apiKey) return "Add your API key (🔑) to get the AI's read.";
    return "";
  }

  // Summarize the previous draft's scene. The result is saved with the book, so it
  // is written once and only replaced when the author asks. Saved by manuscript,
  // draft and scene id, so it lands in the right place even if they've moved on.
  async function generateRewriteSummary(manuscriptId, draftKey, sceneId, content) {
    const statusKey = `${draftKey}:${sceneId}`;
    setSummaryStatus((s) => ({ ...s, [statusKey]: { loading: true } }));
    try {
      // Scale the requested length with the scene so multi-beat scenes get fully
      // covered (≈1 sentence per major beat), and send the WHOLE scene — never a
      // truncated prefix, or the ending beats get silently dropped.
      const sceneText = content.slice(0, 40000); // generous safety cap (~10k words)
      const words = sceneText.trim().split(/\s+/).filter(Boolean).length;
      const target = Math.min(16, Math.max(4, Math.round(words / 180)));
      const payload = {
        model: "claude-haiku-4-5",
        max_tokens: 1500,
        messages: [{ role: "user", content: `Summarize this scene so the author can rewrite it from memory. Cover the ENTIRE scene, from the opening beat through to the very last beat — do NOT stop partway through. Walk through every major event, location or POV shift, character entrance and exit, emotional turn, and key dialogue moment, in the order they occur. This scene is about ${words} words long; aim for roughly ${target} sentences (use more if it is eventful) and make sure your summary actually reaches the scene's ending. DO NOT include any preamble, title, or markdown heading (no "# Scene Summary", no labels). Output only the summary prose itself.\n\nScene:\n${sceneText}` }],
      };
      let text;
      if (IS_ELECTRON) {
        const d = await window.scribe.apiChat(payload);
        text = d.content?.find((c) => c.type === "text")?.text || "";
      } else {
        const resp = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload) });
        const d = await resp.json();
        if (!resp.ok) throw new Error(d?.error?.message || `API ${resp.status}`);
        text = d.content?.find((c) => c.type === "text")?.text || "";
      }
      // Strip any leading markdown heading / label the model adds despite instructions
      // (e.g. "# Scene Summary", "Scene Summary:", "**Summary**").
      const clean = (text || "")
        .replace(/^\s*#{1,6}\s.*(?:\r?\n)+/, "")            // leading "# Heading" line
        .replace(/^\s*\**\s*(scene\s+)?summary\s*\**\s*:?\s*(?:\r?\n)+/i, "") // "Summary:" label line
        .trim();
      if (!clean) throw new Error("The AI sent back an empty summary.");
      saveRewriteSummary(manuscriptId, draftKey, sceneId, { text: clean, sourceHash: hashText(content) });
      setSummaryStatus((s) => ({ ...s, [statusKey]: null }));
    } catch (err) {
      setSummaryStatus((s) => ({ ...s, [statusKey]: { error: err?.message || String(err) } }));
    }
  }

  // Looks through every project, not just the open one: the author may have gone
  // back to the projects page while the summary was being written.
  function saveRewriteSummary(manuscriptId, draftKey, sceneId, rewriteSummary) {
    setData((prev) => ({
      ...prev,
      projects: prev.projects.map((p) => !p.manuscripts.some((m) => m.id === manuscriptId) ? p : {
        ...p, manuscripts: p.manuscripts.map((m) => {
          const draft = m.id === manuscriptId && m.drafts[draftKey];
          if (!draft) return m;
          const acts = draft.acts.map((a) => ({ ...a, chapters: a.chapters.map((c) => !c.scenes.some((sc) => sc.id === sceneId) ? c : {
            ...c, scenes: c.scenes.map((sc) => sc.id !== sceneId ? sc : { ...sc, rewriteSummary }),
          }) }));
          return { ...m, drafts: { ...m.drafts, [draftKey]: { ...draft, acts } } };
        }),
      }),
    }));
  }

  // Write it automatically the first time a scene is opened in a rewrite draft.
  // After that (or after an error) only the button does.
  useEffect(() => {
    if (!canSummarize || savedSummary || activeSummaryStatus) return;
    generateRewriteSummary(activeManuscript.id, activeManuscript.activeDraft, activeSceneId, summarySourceText);
  }, [canSummarize, savedSummary, activeSummaryStatus, activeSceneId]);

  function rewriteSummaryMessage() {
    if (activeSummaryStatus?.loading) return "";
    if (activeSummaryStatus?.error) return `Couldn't write the summary: ${activeSummaryStatus.error}`;
    if (savedSummary) return "";
    if (summarySourceText.length < MIN_SUMMARY_SOURCE_CHARS) return `This scene is empty or very short in ${prevDraft?.label || "the previous draft"}, so there's nothing to summarize yet.`;
    if (!isOnline) return "You're offline. Rewrite summaries need an internet connection.";
    if (IS_ELECTRON && !apiKey) return "Add your API key (🔑) to get a summary.";
    return "";
  }

  function toggleSummaryCollapsed() {
    setData((prev) => ({ ...prev, settings: { ...(prev.settings || {}), rewriteSummaryCollapsed: !prev.settings?.rewriteSummaryCollapsed } }));
  }

  // ── Wordsworth writing helpers ──
  function getManuscriptContext() {
    if (!activeManuscript || !activeDraft) return "";
    const parts = [];
    for (const act of activeDraft.acts) {
      for (const ch of act.chapters) {
        for (const sc of ch.scenes) {
          const text = htmlToText(sc.content || "");
          if (text.trim()) parts.push(text.trim());
        }
      }
    }
    return parts.join("\n\n---\n\n").slice(0, 2000);
  }

  async function wordsWorthWrite(mode) {
    if (!activeScene || wordsWorthWriting) return;
    const currentContent = activeScene.content || "";
    const manuscriptContext = getManuscriptContext();

    const modeInstructions = {
      sentence_finish: `The author has started a sentence but not finished it. Complete ONLY the remainder of that last sentence. Do not start a new sentence. Just finish it and add a period.`,
      sentence: `Write exactly ONE new sentence to continue the story.`,
      paragraph: `Write exactly ONE short paragraph (3-5 sentences) to continue the story.`,
    };

    const badWritingRules = `
CRITICAL RULES FOR YOUR OUTPUT — you MUST follow all of these:
- You are a gloriously bad writer. Think: airport thriller written by someone who has never been to an airport.
- Use at least one tortured metaphor that makes no sense in context.
- Include at least one wildly unnecessary adverb (e.g. "she said, moistly").
- Introduce a minor detail that is aggressively irrelevant (e.g. the exact thread count of someone's shirt at a moment of high drama).
- Name a body part doing something a body part cannot do (e.g. "her elbow thought carefully").
- If it's a paragraph: end on a sentence that sounds profound but is complete nonsense.
- STAY CONNECTED to the characters, setting, and events already established — just write about them badly.
- Output ONLY the text itself. No quotation marks around it. No preamble. No explanation. Just the bad prose.`;

    const prompt = `Here is the manuscript so far for context:\n\n${manuscriptContext}\n\n---\n\nThe current scene being written:\n\n${currentContent}\n\n---\n\n${modeInstructions[mode]}\n\n${badWritingRules}`;

    setWordsWorthWriting(true);
    setWordsWorthDraft("");
    setWordsWorthDraftMode(mode);
    setWordsWorthMessage(
      mode === "sentence_finish" ? "Finishing that sentence with maximum literary destruction…"
        : mode === "sentence" ? "Conjuring a sentence from the void of my imagination…"
        : "Writing a paragraph. Please manage your expectations downward."
    );

    if (!isOnline) {
      setWordsWorthDraft("[Wordsworth is offline and blames the Wi-Fi for his creative block.]");
      setWordsWorthWriting(false);
      return;
    }

    try {
      const payload = {
        model: "claude-haiku-4-5",
        max_tokens: mode === "paragraph" ? 300 : 120,
        messages: [{ role: "user", content: prompt }],
      };

      if (IS_ELECTRON) {
        // Use Electron streaming via IPC
        window.scribe.removeStreamListeners();
        let fullText = "";
        window.scribe.onStreamChunk((chunk) => {
          fullText += chunk;
          setWordsWorthDraft(fullText);
        });
        window.scribe.onStreamDone(() => { setWordsWorthWriting(false); });
        window.scribe.onStreamError((errMsg) => {
          setWordsWorthDraft(`[Wordsworth failed: ${errMsg || "unknown error"}]`);
          setWordsWorthWriting(false);
        });
        await window.scribe.apiChatStream(payload);
      } else {
        // Browser: use fetch streaming
        const resp = await fetch("https://api.anthropic.com/v1/messages", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ ...payload, stream: true }),
        });
        const reader = resp.body.getReader();
        const decoder = new TextDecoder();
        let buffer = "";
        let fullText = "";
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          buffer += decoder.decode(value, { stream: true });
          const lines = buffer.split("\n");
          buffer = lines.pop();
          for (const line of lines) {
            if (!line.startsWith("data: ")) continue;
            const raw = line.slice(6).trim();
            if (raw === "[DONE]") break;
            try {
              const evt = JSON.parse(raw);
              if (evt.type === "content_block_delta" && evt.delta?.type === "text_delta") {
                fullText += evt.delta.text;
                setWordsWorthDraft(fullText);
              }
            } catch {}
          }
        }
        if (!fullText) setWordsWorthDraft("[Wordsworth stared at the page and produced nothing. Even for him, this is bad.]");
        setWordsWorthWriting(false);
      }
    } catch (err) {
      setWordsWorthDraft(`[Wordsworth failed: ${err?.message || err}]`);
      setWordsWorthWriting(false);
    }
  }

  function insertWordsWorthDraft() {
    if (!wordsWorthDraft || !activeSceneId) return;
    const ed = tiptapEditorRef.current;
    if (ed) {
      // Insert as a new paragraph at the end of the document
      const escaped = wordsWorthDraft
        .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
      ed.chain().focus("end").insertContent(`<p>${escaped}</p>`).run();
      // handleContentChange will fire via the editor's onUpdate callback
    } else {
      // Fallback: plain text append
      const currentContent = activeScene?.content || "";
      const newContent = currentContent + (currentContent ? "\n\n" : "") + wordsWorthDraft;
      handleContentChange(newContent);
    }
    setWordsWorthDraft("");
    setWordsWorthDraftMode(null);
    setWordsWorthMessage("I cannot believe you kept that. You're braver than I thought.");
  }

  // Jump the editor to a sentence-opener cluster (clicked in the stats panel)
  function scrollToOpenerCluster(cluster) {
    const ed = tiptapEditorRef.current;
    if (!ed || cluster?.from == null) return;
    const size = ed.state.doc.content.size;
    const from = Math.min(cluster.from, size);
    const to = Math.min(cluster.to ?? cluster.from, size);
    ed.chain().focus().setTextSelection({ from, to }).scrollIntoView().run();
  }

  // Jump the editor to the text an edit suggestion refers to (its `original`).
  // Case-insensitive; searches block-by-block so matches that span marks
  // (bold/italic) still resolve. Returns true if found.
  function scrollToSuggestion(original) {
    const ed = tiptapEditorRef.current;
    if (!ed || !original) return false;
    const target = original.trim().toLowerCase();
    if (!target) return false;
    let from = null, to = null;
    ed.state.doc.descendants((node, pos) => {
      if (from !== null) return false;
      if (!node.isTextblock) return true;
      const { text, map } = blockTextWithMap(node, pos);
      const idx = text.toLowerCase().indexOf(target);
      if (idx !== -1 && idx < map.length) {
        from = map[idx];
        const endIdx = idx + target.length - 1;
        to = (endIdx < map.length ? map[endIdx] : map[map.length - 1]) + 1;
      }
      return false; // don't descend into the textblock's inline content
    });
    if (from == null) return false;
    const size = ed.state.doc.content.size;
    ed.chain().focus().setTextSelection({ from: Math.min(from, size), to: Math.min(to, size) }).scrollIntoView().run();
    return true;
  }

  // ── Crutch-word helpers ──
  function addPersonalCrutchWord(text) {
    const t = (text || "").trim();
    if (!t) return;
    setData((prev) => {
      const settings = prev.settings || {};
      const list = settings.personalCrutchWords || [];
      if (list.some((w) => w.text.toLowerCase() === t.toLowerCase())) return prev;
      return { ...prev, settings: { ...settings, personalCrutchWords: [...list, { id: uid(), text: t }] } };
    });
    setCrutchInput("");
  }
  function removePersonalCrutchWord(id) {
    setData((prev) => {
      const settings = prev.settings || {};
      return { ...prev, settings: { ...settings, personalCrutchWords: (settings.personalCrutchWords || []).filter((w) => w.id !== id) } };
    });
    if (selectedCrutchId === "personal:" + id) setSelectedCrutchId(null);
  }
  function dismissCrutch(flagId) {
    setDismissedCrutch((prev) => { const n = new Set(prev); n.add(flagId); return n; });
    if (selectedCrutchId === flagId) setSelectedCrutchId(null);
  }

  async function openBackupsModal() {
    if (!IS_ELECTRON) return;
    setShowBackupsModal(true);
    setBackupLoading(true);
    try {
      const list = await window.scribe.listBackups();
      setBackupList(Array.isArray(list) ? list : []);
    } catch (e) {
      setBackupList([]);
    } finally {
      setBackupLoading(false);
    }
  }

  async function restoreFromBackup(fileName) {
    if (!IS_ELECTRON || !fileName) return;
    const ok = window.confirm(
      `Restore your manuscripts from the backup dated ${fileName.replace(/^manuscripts-|\.json$/g, "")}?\n\n` +
      `Your current data will be saved as "manuscripts-before-restore.json" first, so this can be undone by hand if needed.`
    );
    if (!ok) return;
    setRestoringBackup(fileName);
    try {
      const restored = await window.scribe.restoreBackup(fileName);
      if (restored && (restored.manuscripts || restored.projects)) {
        setData(migrateLoadedData(restored));
        setActiveSceneId(null);
        setActiveNote(null);
        setActiveKilledDarlingId(null);
        setActiveStructureView(null);
        setAiSuggestions([]);
        setSelectedCrutchId(null);
        setShowBackupsModal(false);
      } else {
        window.alert("That backup could not be read. Try a different one.");
      }
    } catch (e) {
      window.alert("Restore failed: " + (e?.message || "unknown error"));
    } finally {
      setRestoringBackup(null);
    }
  }

  function discardWordsWorthDraft() {
    setWordsWorthDraft("");
    setWordsWorthDraftMode(null);
    setWordsWorthMessage("Probably for the best, honestly. That one was particularly bad even by my standards.");
  }

  function handleSceneSelect(sceneId) {
    // Auto-snapshot the scene we're leaving (throttled + deduped inside).
    if (activeSceneId && activeSceneId !== sceneId) takeSceneSnapshot(activeSceneId, { auto: true });
    setActiveSceneId(sceneId); setActiveNote(null); setActiveKilledDarlingId(null); setActiveStructureView(null); setAiSuggestions([]); setSelectedCrutchId(null); setSelectedInsight(null);
    if (!activeManuscript || !activeDraft) return;
    const scene = findSceneInDraft(activeDraft, sceneId);
    if (!scene) return;
    if (isEditMode) loadAiSuggestions(scene.content);
  }

  // ── notes helpers ──
  function addNoteFile(section) {
    const newFile = { id: uid(), title: "Untitled note", content: "" };
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const notes = deepClone(m.notes);
        notes[section] = [...(notes[section] || []), newFile];
        return { ...m, notes };
      }),
    }));
    setActiveNote({ section, fileId: newFile.id });
    setRenamingNoteId(newFile.id);
    setRenameValue("Untitled note");
  }

  // Open the Characters note that defines a detected character (by note fileId).
  function openCharacterNote(fileId) {
    if (!fileId) return;
    setNoteSectionExpanded((prev) => ({ ...prev, characters: true }));
    setActiveNote({ section: "characters", fileId });
    setActiveSceneId(null); setActiveKilledDarlingId(null); setActiveStructureView(null);
  }

  // Create a Characters note for a detected proper noun that has none yet, then open it.
  function createCharacterNote(name) {
    if (!activeManuscript) return;
    const title = (name || "Untitled").replace(/^./, (c) => c.toUpperCase());
    const newFile = { id: uid(), title, content: "" };
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const notes = deepClone(m.notes);
        notes.characters = [...(notes.characters || []), newFile];
        return { ...m, notes };
      }),
    }));
    setNoteSectionExpanded((prev) => ({ ...prev, characters: true }));
    setActiveNote({ section: "characters", fileId: newFile.id });
    setActiveSceneId(null); setActiveKilledDarlingId(null); setActiveStructureView(null);
  }

  function updateNoteFile(section, fileId, content) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const notes = deepClone(m.notes);
        notes[section] = (notes[section] || []).map((f) => f.id === fileId ? { ...f, content } : f);
        return { ...m, notes };
      }),
    }));
  }

  function renameNoteFile(section, fileId, newTitle) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const notes = deepClone(m.notes);
        notes[section] = (notes[section] || []).map((f) => f.id === fileId ? { ...f, title: newTitle } : f);
        return { ...m, notes };
      }),
    }));
    setRenamingNoteId(null);
  }

  function deleteNoteFile(section, fileId) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const notes = deepClone(m.notes);
        notes[section] = (notes[section] || []).filter((f) => f.id !== fileId);
        return { ...m, notes };
      }),
    }));
    setActiveNote((cur) => (cur && cur.section === section && cur.fileId === fileId ? null : cur));
    setDeletingNote(null);
  }

  function renameChapter(actId, chapterId, newTitle) {
    mutateActiveDraft(activeManuscript.id, (d) => {
      const act = d.acts.find((a) => a.id === actId);
      const ch = act?.chapters.find((c) => c.id === chapterId);
      if (ch) ch.title = newTitle || ch.title;
    });
    setRenamingStructureId(null);
  }

  function renameScene(actId, chapterId, sceneId, newTitle) {
    mutateActiveDraft(activeManuscript.id, (d) => {
      const act = d.acts.find((a) => a.id === actId);
      const ch = act?.chapters.find((c) => c.id === chapterId);
      const sc = ch?.scenes.find((s) => s.id === sceneId);
      if (sc) sc.title = newTitle || sc.title;
    });
    setRenamingStructureId(null);
  }

  // ── project / navigation helpers ──
  function resetActiveSelections() {
    setActiveSceneId(null); setActiveNote(null); setActiveKilledDarlingId(null);
    setActiveStructureView(null); setAiSuggestions([]);
    setSelectedCrutchId(null); setSidebarExpanded({});
  }
  function goToProjects() { setData((p) => ({ ...p, activeProjectId: null })); resetActiveSelections(); }
  function selectProject(id) { setData((p) => ({ ...p, activeProjectId: id })); setDashboardManuscriptId(null); resetActiveSelections(); }
  function selectManuscript(id) { setProjData((p) => ({ ...p, activeManuscriptId: id })); resetActiveSelections(); }
  function goToProjectDashboard() { setProjData((p) => ({ ...p, activeManuscriptId: null })); resetActiveSelections(); }
  function createProject() {
    if (!newProjectTitle.trim()) return;
    const proj = initialProject(newProjectTitle.trim());
    setData((p) => ({ ...p, projects: [...(p.projects || []), proj], activeProjectId: proj.id }));
    setNewProjectTitle(""); setShowNewProject(false); setDashboardManuscriptId(null); resetActiveSelections();
  }
  function renameProject(id, title) {
    const t = (title || "").trim();
    if (!t) { setEditingProjectTitle(false); return; }
    setData((p) => ({ ...p, projects: (p.projects || []).map((pr) => pr.id !== id ? pr : { ...pr, title: t }) }));
    setEditingProjectTitle(false);
  }
  function deleteProject(id) {
    setData((p) => {
      const projects = (p.projects || []).filter((pr) => pr.id !== id);
      return { ...p, projects, activeProjectId: p.activeProjectId === id ? null : p.activeProjectId };
    });
    setShowDeleteProjectId(null);
    resetActiveSelections();
  }

  // ── manuscript/draft helpers ──
  function createManuscript() {
    if (!newManuscriptTitle.trim()) return;
    const m = initialManuscript(newManuscriptTitle.trim());
    setProjData((prev) => ({ ...prev, manuscripts: [...prev.manuscripts, m], activeManuscriptId: m.id }));
    setNewManuscriptTitle(""); setShowNewManuscript(false); setActiveSceneId(null); setActiveNote(null);
  }

  // Import a .docx exported from another writing tool as a new manuscript.
  async function importManuscript() {
    if (importing) return;
    setImporting(true);
    setImportMessage("");
    try {
      let bytes, fileName;
      if (IS_ELECTRON) {
        const res = await window.scribe.importDocx();
        if (!res || res.cancelled) { setImporting(false); return; }
        bytes = res.bytes; fileName = res.fileName;
      } else {
        const file = await pickDocxFile();
        if (!file) { setImporting(false); return; }
        bytes = new Uint8Array(await file.arrayBuffer());
        fileName = file.name;
      }
      const fallbackTitle = (fileName || "Imported Manuscript").replace(/\.docx$/i, "");
      const { manuscript, summary } = await parseDocxToManuscript(bytes, fallbackTitle);
      setProjData((prev) => ({ manuscripts: [...prev.manuscripts, manuscript], activeManuscriptId: manuscript.id }));
      setShowNewManuscript(false);
      setActiveSceneId(null); setActiveNote(null); setActiveKilledDarlingId(null); setActiveStructureView(null);
      setImportMessage(`Imported “${manuscript.title}” — ${summary.acts} act${summary.acts !== 1 ? "s" : ""} · ${summary.chapters} chapter${summary.chapters !== 1 ? "s" : ""} · ${summary.scenes} scene${summary.scenes !== 1 ? "s" : ""}`);
    } catch (err) {
      setImportMessage(`Import failed: ${err?.message || err}`);
    }
    setImporting(false);
  }

  function createNextDraft() {
    if (!activeManuscript) return;
    const sourceDraftKey = activeManuscript.activeDraft;
    const sourceDraft = activeManuscript.drafts[sourceDraftKey];
    const newDraftNumber = (activeManuscript.draftOrder?.length || 1) + 1;
    const key = uid();
    const newDraft = deepClone(sourceDraft);
    newDraft.id = key; newDraft.type = "draft_n"; newDraft.draftType = newDraftType;
    newDraft.draftNumber = newDraftNumber; newDraft.sourceDraftKey = sourceDraftKey;
    newDraft.label = `Draft ${newDraftNumber} — ${newDraftType === "edit" ? "Edit" : "Rewrite"}`;
    forEachScene(newDraft, (sc) => {
      sc.prevDraftContent = sc.content;
      delete sc.rewriteSummary; // it described the draft before this one
      if (newDraftType === "rewrite") sc.content = "";
      sc.dailyWords = {}; sc.timestamps = {}; sc.wordCount = countWords(sc.content);
    });
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => m.id !== activeManuscript.id ? m : { ...m, drafts: { ...m.drafts, [key]: newDraft }, draftOrder: [...(m.draftOrder || ["draft1"]), key], activeDraft: key }),
    }));
    setShowNewDraftModal(false); setActiveSceneId(null);
  }

  function deleteLatestDraft() {
    if (!activeManuscript) return;
    const order = activeManuscript.draftOrder || ["draft1"];
    if (order.length <= 1) return; // can't delete Draft 1
    const keyToDelete = order[order.length - 1];
    const newOrder = order.slice(0, -1);
    const newActiveDraftKey = newOrder[newOrder.length - 1];
    const newDrafts = { ...activeManuscript.drafts };
    delete newDrafts[keyToDelete];
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) =>
        m.id !== activeManuscript.id ? m : { ...m, drafts: newDrafts, draftOrder: newOrder, activeDraft: newActiveDraftKey }
      ),
    }));
    setShowDeleteDraftModal(false);
    setActiveSceneId(null); setAiSuggestions([]);
  }

  function killScene(actId, chapterId, sceneId) {
    if (!activeManuscript || !activeDraft) return;
    const act = activeDraft.acts.find((a) => a.id === actId);
    const ch = act?.chapters.find((c) => c.id === chapterId);
    const sc = ch?.scenes.find((s) => s.id === sceneId);
    if (!sc) return;
    const chIdx = act.chapters.indexOf(ch) + 1;
    const killedItem = {
      id: uid(), killedAt: Date.now(), type: "scene",
      label: `${activeDraft.label} — Chapter ${chIdx} — ${sc.title || sc.content?.slice(0, 30) || "Untitled"}`,
      draftLabel: activeDraft.label, draftNumber: activeDraft.draftNumber,
      actTitle: act.title, chapterTitle: ch.title,
      content: sc.content, scenes: null,
    };
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const drafts = deepClone(m.drafts);
        const act2 = drafts[m.activeDraft].acts.find((a) => a.id === actId);
        const ch2 = act2?.chapters.find((c) => c.id === chapterId);
        if (ch2) ch2.scenes = ch2.scenes.filter((s) => s.id !== sceneId);
        return { ...m, drafts, killedDarlings: [...(m.killedDarlings || []), killedItem] };
      }),
    }));
    if (activeSceneId === sceneId) setActiveSceneId(null);
  }

  function killChapter(actId, chapterId) {
    if (!activeManuscript || !activeDraft) return;
    const act = activeDraft.acts.find((a) => a.id === actId);
    const ch = act?.chapters.find((c) => c.id === chapterId);
    if (!ch) return;
    const chIdx = act.chapters.indexOf(ch) + 1;
    const killedItem = {
      id: uid(), killedAt: Date.now(), type: "chapter",
      label: `${activeDraft.label} — Chapter ${chIdx} (${ch.title})`,
      draftLabel: activeDraft.label, draftNumber: activeDraft.draftNumber,
      actTitle: act.title, chapterTitle: ch.title,
      content: null, scenes: deepClone(ch.scenes),
    };
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const drafts = deepClone(m.drafts);
        const act2 = drafts[m.activeDraft].acts.find((a) => a.id === actId);
        if (act2) act2.chapters = act2.chapters.filter((c) => c.id !== chapterId);
        return { ...m, drafts, killedDarlings: [...(m.killedDarlings || []), killedItem] };
      }),
    }));
    if (ch.scenes.some((s) => s.id === activeSceneId)) setActiveSceneId(null);
  }

  function killAct(actId) {
    if (!activeManuscript || !activeDraft) return;
    const act = activeDraft.acts.find((a) => a.id === actId);
    if (!act) return;
    // Flatten every scene from every chapter so the existing killed-darling
    // viewer (which maps over `scenes`) can render the whole act.
    const flatScenes = (act.chapters || []).flatMap((ch, ci) =>
      (ch.scenes || []).map((s) => ({
        ...deepClone(s),
        title: `${ch.title || `Chapter ${ci + 1}`} — ${s.title || "Untitled"}`,
      }))
    );
    const killedItem = {
      id: uid(), killedAt: Date.now(), type: "act",
      label: `${activeDraft.label} — ${act.title || "Untitled act"}`,
      draftLabel: activeDraft.label, draftNumber: activeDraft.draftNumber,
      actTitle: act.title, chapterTitle: null,
      content: null, scenes: flatScenes,
    };
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== activeManuscript.id) return m;
        const drafts = deepClone(m.drafts);
        const d = drafts[m.activeDraft];
        if (d) d.acts = d.acts.filter((a) => a.id !== actId);
        return { ...m, drafts, killedDarlings: [...(m.killedDarlings || []), killedItem] };
      }),
    }));
    // Clear any active selection that pointed into the deleted act.
    const killedSceneIds = new Set(
      (act.chapters || []).flatMap((ch) => (ch.scenes || []).map((s) => s.id))
    );
    if (killedSceneIds.has(activeSceneId)) setActiveSceneId(null);
    if (activeStructureView?.type === "act" && activeStructureView.actId === actId) {
      setActiveStructureView(null);
    }
  }

  function deleteKilledDarling(id) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) =>
        m.id !== activeManuscript.id ? m : { ...m, killedDarlings: (m.killedDarlings || []).filter((k) => k.id !== id) }
      ),
    }));
    if (activeKilledDarlingId === id) setActiveKilledDarlingId(null);
  }

  function handleDrop(e) {
    e.preventDefault();
    const drag = dragItemRef.current;
    const over = dragOverItemRef.current;
    setDragOverId(null);
    if (!drag || !over || drag.id === over.id) { dragItemRef.current = null; dragOverItemRef.current = null; return; }

    mutateActiveDraft(activeManuscript.id, (d) => {
      // ── Move a SCENE — within its chapter, into another chapter, or onto a chapter header ──
      if (drag.type === "scene") {
        const srcCh = d.acts.find((a) => a.id === drag.actId)?.chapters.find((c) => c.id === drag.chapterId);
        if (!srcCh) return;
        const sIdx = srcCh.scenes.findIndex((s) => s.id === drag.sceneId);
        if (sIdx < 0) return;
        let tgtCh = null, tgtIdx = -1;
        if (over.type === "scene") {
          tgtCh = d.acts.find((a) => a.id === over.actId)?.chapters.find((c) => c.id === over.chapterId);
          tgtIdx = tgtCh ? tgtCh.scenes.findIndex((s) => s.id === over.sceneId) : -1;
        } else if (over.type === "chapter") {
          tgtCh = d.acts.find((a) => a.id === over.actId)?.chapters.find((c) => c.id === over.chapterId);
          tgtIdx = tgtCh ? tgtCh.scenes.length : -1; // drop on header → append
        }
        if (!tgtCh || tgtIdx < 0) return;
        const [rem] = srcCh.scenes.splice(sIdx, 1);
        if (srcCh === tgtCh && sIdx < tgtIdx) tgtIdx--; // compensate for removal
        tgtCh.scenes.splice(tgtIdx, 0, rem);
        return;
      }
      // ── Move a CHAPTER — within its act, into another act, or onto an act header ──
      if (drag.type === "chapter") {
        const srcAct = d.acts.find((a) => a.id === drag.actId);
        if (!srcAct) return;
        const cIdx = srcAct.chapters.findIndex((c) => c.id === drag.chapterId);
        if (cIdx < 0) return;
        let tgtAct = null, tgtIdx = -1;
        if (over.type === "chapter") {
          tgtAct = d.acts.find((a) => a.id === over.actId);
          tgtIdx = tgtAct ? tgtAct.chapters.findIndex((c) => c.id === over.chapterId) : -1;
        } else if (over.type === "act") {
          tgtAct = d.acts.find((a) => a.id === over.actId);
          tgtIdx = tgtAct ? tgtAct.chapters.length : -1; // drop on header → append
        }
        if (!tgtAct || tgtIdx < 0) return;
        const [rem] = srcAct.chapters.splice(cIdx, 1);
        if (srcAct === tgtAct && cIdx < tgtIdx) tgtIdx--;
        tgtAct.chapters.splice(tgtIdx, 0, rem);
        return;
      }
      // ── Reorder an ACT ──
      if (drag.type === "act" && over.type === "act") {
        const from = d.acts.findIndex((a) => a.id === drag.actId);
        let to = d.acts.findIndex((a) => a.id === over.actId);
        if (from < 0 || to < 0) return;
        const [rem] = d.acts.splice(from, 1);
        if (from < to) to--;
        d.acts.splice(to, 0, rem);
      }
    });
    dragItemRef.current = null;
    dragOverItemRef.current = null;
  }

  function navigateFind(dir) {
    if (!findMatches.length) return;
    const next = (findMatchIndex + dir + findMatches.length) % findMatches.length;
    setFindMatchIndex(next);
    const m = findMatches[next];
    if (m.sceneId !== activeSceneId) {
      pendingSelectRef.current = { query: findQuery, occurrenceInScene: m.occurrenceInScene };
      setActiveSceneId(m.sceneId); setActiveNote(null); setActiveKilledDarlingId(null); setActiveStructureView(null);
      setAiSuggestions([]);
    } else {
      requestAnimationFrame(() => {
        const ed = tiptapEditorRef.current;
        if (!ed) return;
        const q = findQuery.toLowerCase();
        let found = 0, from = null, to = null;
        ed.state.doc.nodesBetween(0, ed.state.doc.content.size, (node, pos) => {
          if (from !== null) return false;
          if (node.isText) {
            let i = 0; const t = node.text.toLowerCase();
            while ((i = t.indexOf(q, i)) !== -1) {
              if (found === m.occurrenceInScene) { from = pos + i; to = pos + i + findQuery.length; return false; }
              found++; i += q.length;
            }
          }
        });
        if (from !== null) ed.chain().focus().setTextSelection({ from, to }).run();
      });
    }
  }

  function replaceCurrentMatch() {
    if (!findMatches.length || !activeDraft) return;
    const m = findMatches[Math.min(findMatchIndex, findMatches.length - 1)];
    const sc = findSceneInDraft(activeDraft, m.sceneId);
    if (!sc) return;
    const newContent = replaceTextInHtml(sc.content || "", findQuery, replaceQuery, m.occurrenceInScene);
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((man) => {
        if (man.id !== activeManuscript.id) return man;
        const drafts = deepClone(man.drafts);
        const d = drafts[man.activeDraft];
        for (const act of d.acts) for (const ch of act.chapters) { const s = ch.scenes.find((s) => s.id === m.sceneId); if (s) { s.content = newContent; s.wordCount = countWords(newContent); } }
        return { ...man, drafts };
      }),
    }));
    // Sync TipTap editor if this is the active scene
    if (m.sceneId === activeSceneId && tiptapEditorRef.current) {
      tiptapEditorRef.current.commands.setContent(newContent, false);
    }
  }

  function replaceAllMatches() {
    if (!findMatches.length || !activeDraft) return;
    // Collect which scene IDs have matches so we only touch those
    const affectedIds = new Set(findMatches.map((m) => m.sceneId));
    let newActiveContent = null;
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((man) => {
        if (man.id !== activeManuscript.id) return man;
        const drafts = deepClone(man.drafts);
        const d = drafts[man.activeDraft];
        for (const act of d.acts) for (const ch of act.chapters) for (const sc of ch.scenes) {
          if (affectedIds.has(sc.id) && sc.content) {
            sc.content = replaceAllTextInHtml(sc.content, findQuery, replaceQuery);
            sc.wordCount = countWords(sc.content);
            if (sc.id === activeSceneId) newActiveContent = sc.content;
          }
        }
        return { ...man, drafts };
      }),
    }));
    // Sync TipTap editor for active scene
    if (newActiveContent !== null && tiptapEditorRef.current) {
      tiptapEditorRef.current.commands.setContent(newActiveContent, false);
    }
    setFindMatchIndex(0);
  }

  function saveGoals() {
    const { enabled, manuscriptTarget, dailyTarget } = goalsForm;
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => m.id !== activeManuscript.id ? m : {
        ...m,
        goals: {
          ...(m.goals || {}),
          enabled,
          manuscriptTarget: manuscriptTarget ? parseInt(manuscriptTarget, 10) : null,
          dailyTarget: dailyTarget ? parseInt(dailyTarget, 10) : null,
        },
      }),
    }));
    setShowGoalsModal(false);
  }

  function clearKilledDarlings() {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) =>
        m.id !== activeManuscript.id ? m : { ...m, killedDarlings: [] }
      ),
    }));
    setActiveKilledDarlingId(null);
  }

  function switchDraft(draftKey) {
    setProjData((prev) => ({ ...prev, manuscripts: prev.manuscripts.map((m) => m.id !== prev.activeManuscriptId ? m : { ...m, activeDraft: draftKey }) }));
    setActiveSceneId(null); setActiveKilledDarlingId(null); setActiveStructureView(null); setAiSuggestions([]);
  }

  function mutateActiveDraft(manuscriptId, fn) {
    setProjData((prev) => ({
      ...prev,
      manuscripts: prev.manuscripts.map((m) => {
        if (m.id !== manuscriptId) return m;
        const draft = deepClone(m.drafts[m.activeDraft]); fn(draft);
        return { ...m, drafts: { ...m.drafts, [m.activeDraft]: draft } };
      }),
    }));
  }

  function addAct() { mutateActiveDraft(activeManuscript.id, (d) => { d.acts.push({ id: uid(), title: `Act ${d.acts.length + 1}`, chapters: [{ id: uid(), title: "Chapter 1", scenes: [{ id: uid(), title: "Scene 1", content: "", wordCount: 0, dailyWords: {}, timestamps: {} }] }] }); }); }
  function addChapter(actId) { mutateActiveDraft(activeManuscript.id, (d) => { const act = d.acts.find((a) => a.id === actId); if (act) act.chapters.push({ id: uid(), title: `Chapter ${act.chapters.length + 1}`, scenes: [{ id: uid(), title: "Scene 1", content: "", wordCount: 0, dailyWords: {}, timestamps: {} }] }); }); }
  function addScene(actId, chapterId) { mutateActiveDraft(activeManuscript.id, (d) => { const act = d.acts.find((a) => a.id === actId); if (!act) return; const ch = act.chapters.find((c) => c.id === chapterId); if (ch) ch.scenes.push({ id: uid(), title: `Scene ${ch.scenes.length + 1}`, content: "", wordCount: 0, dailyWords: {}, timestamps: {} }); }); }
  function toggleSidebar(key) { setSidebarExpanded((prev) => ({ ...prev, [key]: !prev[key] })); }
  function toggleNoteSection(key) { setNoteSectionExpanded((prev) => ({ ...prev, [key]: !prev[key] })); }

  // ── Word export ──────────────────────────────────────────────────────────────
  async function exportToDocx(draftKey) {
    if (!activeManuscript) return;
    const draft = activeManuscript.drafts[draftKey];
    if (!draft) return;
    setExportingDraft(true);
    try {
      const children = [];

      // Title
      children.push(new Paragraph({
        heading: HeadingLevel.TITLE,
        children: [new TextRun({ text: activeManuscript.title, bold: true, size: 48, font: "Georgia" })],
        spacing: { after: 400 },
      }));

      // Draft label
      children.push(new Paragraph({
        children: [new TextRun({ text: draft.label, size: 24, color: "666666", font: "Arial" })],
        spacing: { after: 800 },
      }));

      for (const act of draft.acts) {
        // Act heading
        children.push(new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: act.title, bold: true, size: 36, font: "Arial" })],
          spacing: { before: 480, after: 240 },
        }));

        for (const ch of act.chapters) {
          // Chapter heading
          children.push(new Paragraph({
            heading: HeadingLevel.HEADING_2,
            children: [new TextRun({ text: ch.title, bold: true, size: 28, font: "Arial" })],
            spacing: { before: 360, after: 180 },
          }));

          for (const sc of ch.scenes) {
            if (!sc.content?.trim()) continue;
            // Scene separator / label (small caps style)
            children.push(new Paragraph({
              children: [new TextRun({ text: `◆  ${sc.title || "Scene"}  ◆`, size: 18, color: "888888", font: "Arial" })],
              alignment: AlignmentType.CENTER,
              spacing: { before: 240, after: 200 },
            }));

            // Scene content — parse HTML to preserve bold/italic/underline formatting.
            // First paragraph of each scene has no indent (standard typographic convention).
            const htmlContent = plainTextToHtml(sc.content || "");
            const dom = new DOMParser().parseFromString(htmlContent, "text/html");
            const pNodes = Array.from(dom.body.querySelectorAll("p"));
            if (pNodes.length === 0) {
              // Fallback: treat whole body as one paragraph
              const runs = getRunsFromNode(dom.body);
              if (runs.length) children.push(new Paragraph({ children: runs, spacing: { after: 0 } }));
            } else {
              pNodes.forEach((pNode, paraIdx) => {
                const runs = getRunsFromNode(pNode);
                if (runs.length) {
                  children.push(new Paragraph({
                    children: runs,
                    spacing: { after: 0 },
                    ...(paraIdx > 0 && { indent: { firstLine: 720 } }),
                  }));
                }
              });
            }
          }
        }
      }

      const doc = new Document({
        styles: {
          default: {
            document: { run: { font: "Georgia", size: 24 } },
          },
          paragraphStyles: [
            { id: "Title", name: "Title", basedOn: "Normal", next: "Normal",
              run: { bold: true, size: 48, font: "Georgia" },
              paragraph: { spacing: { before: 0, after: 400 } } },
            { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 36, bold: true, font: "Arial" },
              paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 } },
            { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 28, bold: true, font: "Arial" },
              paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 1 } },
          ],
        },
        sections: [{
          properties: {
            page: {
              size: { width: 12240, height: 15840 },
              margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
            },
          },
          children,
        }],
      });

      // Use toBlob() — browser-safe (toBuffer() requires Node's global Buffer which
      // isn't available in Electron's renderer with nodeIntegration: false)
      const blob = await Packer.toBlob(doc);
      const safeName = activeManuscript.title.replace(/[^a-z0-9]/gi, "_").toLowerCase();
      const fileName = `${safeName}_${draft.label.replace(/[^a-z0-9]/gi, "_").toLowerCase()}.docx`;

      if (IS_ELECTRON) {
        const arrayBuffer = await blob.arrayBuffer();
        const uint8 = new Uint8Array(arrayBuffer);
        const result = await window.scribe.exportDocx(Array.from(uint8), fileName);
        if (result?.cancelled) {
          // User dismissed the save dialog — no-op
        }
      } else {
        // Browser fallback: trigger download
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url; a.download = fileName; a.click();
        URL.revokeObjectURL(url);
      }
    } catch (err) {
      console.error("Export failed:", err);
      alert(`Export failed: ${err.message}`);
    } finally {
      setExportingDraft(false);
    }
  }

  // ── API key management ───────────────────────────────────────────────────────
  async function handleSaveApiKey() {
    if (!apiKeyInput.trim()) return;
    setApiKeySaving(true);
    if (IS_ELECTRON) {
      await window.scribe.saveApiKey(apiKeyInput.trim());
      setApiKey(apiKeyInput.trim());
    }
    setApiKeySaving(false);
    setShowApiKeyModal(false);
    setApiKeyInput("");
  }

  // ── Styles ──────────────────────────────────────────────────────────────────
  const C = "#1a1917", CB = "#121110", BORDER = "#2e2c29", ACCENT = "#b0a898", MUTED = "#7a7268", DIM = "#5a5550", TEXT = "#e8e4dc", SUBTEXT = "#9a9288", ACTIVE_BG = "#232018";

  const S = {
    app: { display: "flex", height: "100vh", fontFamily: "'Georgia', serif", background: C, color: TEXT, overflow: "hidden" },
    sidebar: (open) => ({ width: open ? 240 : 0, minWidth: open ? 240 : 0, background: CB, borderRight: open ? `1px solid ${BORDER}` : "none", display: "flex", flexDirection: "column", overflow: "hidden", flexShrink: 0, transition: "width 0.2s ease, min-width 0.2s ease" }),
    scrollArea: { overflow: "auto", flex: 1 },
    sidebarHeader: { padding: "40px 14px 10px", borderBottom: `1px solid ${BORDER}`, display: "flex", justifyContent: "space-between", alignItems: "center" },
    sec: { padding: "14px 14px 4px", borderTop: `1px solid ${BORDER}` },
    secLabel: { fontSize: 12, fontWeight: 700, letterSpacing: "0.15em", textTransform: "uppercase", color: SUBTEXT, marginBottom: 8 },
    mItem: (a) => ({ padding: "7px 14px", cursor: "pointer", fontSize: 15, color: a ? "#d4cdc4" : SUBTEXT, background: a ? ACTIVE_BG : "transparent", borderLeft: `3px solid ${a ? ACCENT : "transparent"}`, transition: "all 0.15s", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }),
    treeItem: (a, i) => ({ padding: `5px 10px 5px ${12 + i * 14}px`, cursor: "pointer", fontSize: 14, color: a ? "#d4cdc4" : "#8a8278", background: a ? ACTIVE_BG : "transparent", borderLeft: `2px solid ${a ? ACCENT : "transparent"}`, display: "flex", alignItems: "center", gap: 5 }),
    treeHdr: (i) => ({ padding: `5px 10px 5px ${12 + i * 14}px`, cursor: "pointer", fontSize: 14, color: SUBTEXT, display: "flex", alignItems: "center", gap: 5, userSelect: "none" }),
    addBtn: (i) => ({ padding: `3px 10px 3px ${12 + i * 14}px`, fontSize: 13, color: SUBTEXT, cursor: "pointer", display: "flex", alignItems: "center", gap: 4 }),
    main: { flex: 1, display: "flex", flexDirection: "column", overflow: "hidden", minWidth: 0 },
    toolbar: { padding: "8px 16px", borderBottom: `1px solid ${BORDER}`, display: "flex", alignItems: "center", gap: 8, background: "#12121f", flexShrink: 0 },
    panelToggleBtn: { background: "transparent", border: `1px solid ${BORDER}`, borderRadius: 4, color: DIM, fontSize: 12, cursor: "pointer", padding: "4px 8px", lineHeight: 1, display: "flex", alignItems: "center", gap: 4, flexShrink: 0 },
    badge: (t) => ({ padding: "3px 10px", borderRadius: 20, fontSize: 11, fontWeight: 600, background: t === "draft1" ? "#1a2a1a" : t === "edit" ? "#181e24" : "#22201a", color: t === "draft1" ? "#6abf6a" : t === "edit" ? "#6a9abf" : "#c8a870", border: `1px solid ${t === "draft1" ? "#2a4a2a" : t === "edit" ? "#243040" : "#3a3020"}`, flexShrink: 0 }),
    editorArea: { flex: 1, display: "flex", overflow: "hidden" },
    editorMain: { flex: 1, display: "flex", flexDirection: "column", overflow: "hidden", padding: "24px 40px" },
    textarea: (d1) => ({ flex: 1, background: "transparent", border: "none", outline: "none", color: "#ddddf0", fontSize: 16, lineHeight: 1.8, fontFamily: d1 ? "'Comic Sans MS', 'Comic Sans', cursive" : "'Georgia', serif", resize: "none", padding: 0 }),
    rightPanel: (open) => ({ width: open ? 280 : 0, minWidth: open ? 280 : 0, background: CB, borderLeft: open ? `1px solid ${BORDER}` : "none", overflow: "auto", padding: open ? 16 : 0, flexShrink: 0, transition: "width 0.2s ease, min-width 0.2s ease, padding 0.2s ease" }),
    wordsWorthWrap: (sh) => ({ background: C, border: `1px solid #3a3830`, borderRadius: 8, padding: 12, marginBottom: 16, animation: sh ? "shake 0.4s ease" : "none" }),
    sugCard: (t) => ({ background: C, border: `1px solid ${t === "spelling" ? "#4a2a2a" : t === "grammar" ? "#2a4a2a" : t === "punctuation" ? "#2a3a4a" : t === "flow" ? "#3a2a4a" : "#2a2a4a"}`, borderRadius: 6, padding: 10, marginBottom: 8, fontSize: 12 }),
    statsRow: { display: "flex", gap: 8, marginBottom: 16 },
    statBox: { flex: 1, background: C, border: `1px solid ${BORDER}`, borderRadius: 6, padding: "8px 10px", textAlign: "center" },
    statNum: { fontSize: 20, fontWeight: 700, color: "#d4cdc4", display: "block" },
    statLabel: { fontSize: 12, color: SUBTEXT, textTransform: "uppercase", letterSpacing: "0.08em" },
    welcome: { flex: 1, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", gap: 16 },
    overlay: { position: "fixed", top: 0, left: 0, right: 0, bottom: 0, background: "rgba(0,0,0,0.7)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 100 },
    modal: { background: C, border: "1px solid #3a3830", borderRadius: 10, padding: 28, minWidth: 360, maxWidth: 500 },
    input: { width: "100%", background: CB, border: "1px solid #3a3830", borderRadius: 6, padding: "9px 12px", color: TEXT, fontSize: 14, fontFamily: "inherit", boxSizing: "border-box", marginTop: 6 },
    btnPrimary: { padding: "9px 20px", background: ACCENT, border: "none", borderRadius: 6, color: "#fff", fontSize: 14, cursor: "pointer", fontFamily: "inherit" },
    btnGhost: { padding: "9px 20px", background: "transparent", border: "1px solid #3a3830", borderRadius: 6, color: "#6a6560", fontSize: 14, cursor: "pointer", fontFamily: "inherit" },
    notesArea: { flex: 1, background: "transparent", border: "none", outline: "none", color: "#c8c8e0", fontSize: 14, fontFamily: "'Courier New', monospace", lineHeight: 1.7, resize: "none", width: "100%", minHeight: 0 },
  };

  const draftTypeCard = (type) => ({ flex: 1, padding: 16, borderRadius: 8, border: `2px solid ${newDraftType === type ? ACCENT : BORDER}`, cursor: "pointer", background: newDraftType === type ? ACTIVE_BG : "transparent", transition: "all 0.15s" });

  const onToggleSummary = useStableHandler(toggleSummaryCollapsed);
  const onGenerateSummary = useStableHandler(() => generateRewriteSummary(activeManuscript.id, activeManuscript.activeDraft, activeSceneId, summarySourceText));
  const onOpenerClusterClick = useStableHandler(scrollToOpenerCluster);
  const onDismissCrutch = useStableHandler(dismissCrutch);
  const onAddPersonalCrutch = useStableHandler(addPersonalCrutchWord);
  const onRemovePersonalCrutch = useStableHandler(removePersonalCrutchWord);
  const onOpenCharacterNote = useStableHandler(openCharacterNote);
  const onCreateCharacterNote = useStableHandler(createCharacterNote);
  const toggleOpenerHighlight = useStableHandler(() => setOpenerHighlightOn((v) => !v));
  const toggleCrutchHighlight = useStableHandler(() => setCrutchHighlightOn((v) => !v));
  const onKillAct = useStableHandler(killAct);
  const onKillChapter = useStableHandler(killChapter);
  const onKillScene = useStableHandler(killScene);
  const onRenameChapter = useStableHandler(renameChapter);
  const onRenameScene = useStableHandler(renameScene);
  const onHandleDrop = useStableHandler(handleDrop);
  const onHandleSceneSelect = useStableHandler(handleSceneSelect);
  const onAddScene = useStableHandler(addScene);
  const onAddChapter = useStableHandler(addChapter);
  const onAddAct = useStableHandler(addAct);

  // The sidebar's act/chapter/scene tree shows only ids, titles and selection, so
  // it is redrawn when those change, not on every keystroke. Anything else the tree
  // starts to display must be added to structureKey or the dependency list, and
  // component functions must be called through the stable on… handlers above.
  const structureKey = activeDraft
    ? JSON.stringify(activeDraft.acts.map((a) => [a.id, a.title, a.chapters.map((c) => [c.id, c.title, c.scenes.map((sc) => [sc.id, sc.title])])]))
    : "";
  const structureTree = useMemo(() => activeDraft && (
              <div style={S.sec}>
                <div style={S.secLabel}>Structure</div>
                {activeDraft.acts.map((act, actIdx) => (
                  <div key={act.id}
                    draggable={renamingStructureId !== act.id}
                    onDragStart={(e) => { dragItemRef.current = { type: "act", actId: act.id, id: act.id, index: actIdx }; e.dataTransfer.effectAllowed = "move"; }}
                    onDragOver={(e) => { e.preventDefault(); setDragOverId(act.id); dragOverItemRef.current = { type: "act", actId: act.id, id: act.id, index: actIdx }; }}
                    onDrop={onHandleDrop}
                    onDragEnd={() => { dragItemRef.current = null; dragOverItemRef.current = null; setDragOverId(null); }}>
                    <div style={{ ...S.treeHdr(0), justifyContent: "space-between", cursor: "grab", background: activeStructureView?.type === "act" && activeStructureView?.actId === act.id ? ACTIVE_BG : "transparent", borderLeft: `2px solid ${activeStructureView?.type === "act" && activeStructureView?.actId === act.id ? ACCENT : "transparent"}`, borderTop: dragOverId === act.id ? `2px solid ${ACCENT}` : "2px solid transparent" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 5, flex: 1, overflow: "hidden", cursor: "pointer" }}
                        onClick={() => { setActiveStructureView({ type: "act", actId: act.id }); setActiveSceneId(null); setActiveNote(null); setActiveKilledDarlingId(null); }}>
                        <span style={{ fontSize: 10, color: DIM, flexShrink: 0 }} onClick={(e) => { e.stopPropagation(); toggleSidebar(act.id); }}>{sidebarExpanded[act.id] === false ? "▶" : "▼"}</span>
                        <span style={{ fontSize: 14, color: "#a09890", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>📖 {act.title}</span>
                      </div>
                      {activeDraft.acts.length > 1 && (
                        <span title="Send to Kill Your Darlings" onClick={(e) => { e.stopPropagation(); onKillAct(act.id); }}
                          style={{ fontSize: 11, color: DIM, cursor: "pointer", flexShrink: 0, opacity: 0.5, paddingRight: 4, lineHeight: 1 }}>✕</span>
                      )}
                    </div>
                    {sidebarExpanded[act.id] !== false && act.chapters.map((ch, chIdx) => (
                      <div key={ch.id}
                        draggable={renamingStructureId !== ch.id}
                        onDragStart={(e) => { e.stopPropagation(); dragItemRef.current = { type: "chapter", actId: act.id, chapterId: ch.id, id: ch.id, index: chIdx }; e.dataTransfer.effectAllowed = "move"; }}
                        onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setDragOverId(ch.id); dragOverItemRef.current = { type: "chapter", actId: act.id, chapterId: ch.id, id: ch.id, index: chIdx }; }}
                        onDrop={(e) => { e.stopPropagation(); onHandleDrop(e); }}
                        onDragEnd={(e) => { e.stopPropagation(); dragItemRef.current = null; dragOverItemRef.current = null; setDragOverId(null); }}>
                        <div style={{ ...S.treeHdr(1), justifyContent: "space-between", cursor: "grab", background: activeStructureView?.type === "chapter" && activeStructureView?.chapterId === ch.id ? ACTIVE_BG : "transparent", borderLeft: `2px solid ${activeStructureView?.type === "chapter" && activeStructureView?.chapterId === ch.id ? ACCENT : "transparent"}`, borderTop: dragOverId === ch.id ? `2px solid ${ACCENT}` : "2px solid transparent" }}>
                          <div style={{ display: "flex", alignItems: "center", gap: 5, flex: 1, overflow: "hidden", cursor: "pointer" }}
                            onClick={() => { if (renamingStructureId !== ch.id) { setActiveStructureView({ type: "chapter", actId: act.id, chapterId: ch.id }); setActiveSceneId(null); setActiveNote(null); setActiveKilledDarlingId(null); } }}>
                            <span style={{ fontSize: 9, color: DIM, flexShrink: 0 }} onClick={(e) => { e.stopPropagation(); toggleSidebar(ch.id); }}>{sidebarExpanded[ch.id] === false ? "▶" : "▼"}</span>
                            {renamingStructureId === ch.id ? (
                              <input autoFocus value={renameValue} onChange={(e) => setRenameValue(e.target.value)}
                                onBlur={() => onRenameChapter(act.id, ch.id, renameValue)}
                                onKeyDown={(e) => { if (e.key === "Enter") onRenameChapter(act.id, ch.id, renameValue); if (e.key === "Escape") setRenamingStructureId(null); e.stopPropagation(); }}
                                onClick={(e) => e.stopPropagation()}
                                style={{ background: "transparent", border: "none", outline: "none", color: "#d4cdc4", fontSize: 12, fontFamily: "inherit", width: "100%", padding: 0 }} />
                            ) : (
                              <span style={{ fontSize: 14, color: "#8a8278", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}
                                onDoubleClick={(e) => { e.stopPropagation(); setRenamingStructureId(ch.id); setRenameValue(ch.title); }}>
                                📄 {ch.title}
                              </span>
                            )}
                          </div>
                          <span title="Send to Kill Your Darlings" onClick={(e) => { e.stopPropagation(); onKillChapter(act.id, ch.id); }}
                            style={{ fontSize: 11, color: DIM, cursor: "pointer", flexShrink: 0, opacity: 0.5, paddingRight: 4, lineHeight: 1 }}>✕</span>
                        </div>
                        {sidebarExpanded[ch.id] !== false && ch.scenes.map((sc, scIdx) => (
                          <div key={sc.id}
                            draggable={renamingStructureId !== sc.id}
                            onDragStart={(e) => { e.stopPropagation(); dragItemRef.current = { type: "scene", actId: act.id, chapterId: ch.id, sceneId: sc.id, id: sc.id, index: scIdx }; e.dataTransfer.effectAllowed = "move"; }}
                            onDragOver={(e) => { e.preventDefault(); e.stopPropagation(); setDragOverId(sc.id); dragOverItemRef.current = { type: "scene", actId: act.id, chapterId: ch.id, sceneId: sc.id, id: sc.id, index: scIdx }; }}
                            onDrop={(e) => { e.stopPropagation(); onHandleDrop(e); }}
                            onDragEnd={(e) => { e.stopPropagation(); dragItemRef.current = null; dragOverItemRef.current = null; setDragOverId(null); }}
                            style={{ ...S.treeItem(activeSceneId === sc.id && !isNotesView && !isKydView && !isStructureView, 2), justifyContent: "space-between", paddingRight: 4, cursor: "grab", borderTop: dragOverId === sc.id ? `2px solid ${ACCENT}` : "2px solid transparent" }}>
                            <span style={{ display: "flex", alignItems: "center", gap: 5, flex: 1, overflow: "hidden" }} onClick={() => { if (renamingStructureId !== sc.id) onHandleSceneSelect(sc.id); }}>
                              <span style={{ fontSize: 12, flexShrink: 0 }}>◆</span>
                              {renamingStructureId === sc.id ? (
                                <input autoFocus value={renameValue} onChange={(e) => setRenameValue(e.target.value)}
                                  onBlur={() => onRenameScene(act.id, ch.id, sc.id, renameValue)}
                                  onKeyDown={(e) => { if (e.key === "Enter") onRenameScene(act.id, ch.id, sc.id, renameValue); if (e.key === "Escape") setRenamingStructureId(null); e.stopPropagation(); }}
                                  onClick={(e) => e.stopPropagation()}
                                  style={{ background: "transparent", border: "none", outline: "none", color: "#d4cdc4", fontSize: 12, fontFamily: "inherit", width: "100%", padding: 0 }} />
                              ) : (
                                <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}
                                  onDoubleClick={(e) => { e.stopPropagation(); setRenamingStructureId(sc.id); setRenameValue(sc.title); }}>
                                  {sc.title}
                                </span>
                              )}
                            </span>
                            <span title="Send to Kill Your Darlings" onClick={(e) => { e.stopPropagation(); onKillScene(act.id, ch.id, sc.id); }}
                              style={{ fontSize: 10, color: DIM, cursor: "pointer", flexShrink: 0, opacity: 0.5, marginLeft: 2, lineHeight: 1 }}>✕</span>
                          </div>
                        ))}
                        <div style={S.addBtn(2)} onClick={() => onAddScene(act.id, ch.id)}><span style={{ fontSize: 10 }}>+</span> scene</div>
                      </div>
                    ))}
                    <div style={S.addBtn(1)} onClick={() => onAddChapter(act.id)}><span style={{ fontSize: 10 }}>+</span> chapter</div>
                  </div>
                ))}
                {isDraft1 && <div style={S.addBtn(0)} onClick={onAddAct}><span style={{ fontSize: 10 }}>+</span> act</div>}

              </div>
  ), [structureKey, activeManuscript?.id, activeManuscript?.activeDraft, isDraft1, sidebarExpanded, activeStructureView,
    renamingStructureId, renameValue, dragOverId, activeSceneId, isNotesView, isKydView, isStructureView]);

  return (
    <div style={S.app}>
      <style>{`
        @keyframes shake{0%,100%{transform:translateX(0)}20%{transform:translateX(-6px)}40%{transform:translateX(6px)}60%{transform:translateX(-4px)}80%{transform:translateX(4px)}}
        ::-webkit-scrollbar{width:4px;height:4px}::-webkit-scrollbar-track{background:transparent}::-webkit-scrollbar-thumb{background:#2e2c29;border-radius:2px}
        .rewrite-summary-scroll::-webkit-scrollbar{width:6px}.rewrite-summary-scroll::-webkit-scrollbar-thumb{background:#5a5550;border-radius:3px}
        button:hover{opacity:0.85}
        .note-file-row:hover .note-file-rename{opacity:1!important}
        .proj-card:hover{border-color:#5a5650!important}
      `}</style>

      {(!activeProject) ? (
        /* ── PROJECTS LANDING ── */
        <div style={{ flex: 1, overflowY: "auto", display: "flex", flexDirection: "column", alignItems: "center", padding: "60px 24px" }}>
          <div style={{ width: "100%", maxWidth: 760 }}>
            <div style={{ fontSize: 26, fontWeight: 700, color: "#d4cdc4", letterSpacing: "0.05em", marginBottom: 4 }}>✦ Scribe</div>
            <div style={{ fontSize: 14, color: MUTED, marginBottom: 32 }}>Your projects. A project can hold one book or a whole series.</div>
            {!dataLoaded ? (
              <div style={{ fontSize: 13, color: DIM, padding: "24px 0" }}>Loading…</div>
            ) : (data.projects || []).length === 0 ? (
              <div style={{ ...S.welcome, padding: "60px 0" }}>
                <div style={{ fontSize: 40 }}>✦</div>
                <div style={{ fontSize: 20, color: "#d4cdc4", fontStyle: "italic" }}>Welcome to Scribe</div>
                <div style={{ fontSize: 14, color: MUTED, maxWidth: 360, textAlign: "center", lineHeight: 1.7 }}>A writing companion built for getting drafts done. Create a project to begin — each project can contain multiple books.</div>
                <button style={S.btnPrimary} onClick={() => { setNewProjectTitle(""); setShowNewProject(true); }}>Create your first project</button>
              </div>
            ) : (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(220px, 1fr))", gap: 14 }}>
                {(data.projects || []).map((p) => {
                  const books = p.manuscripts?.length || 0;
                  const words = projectTotalWords(p);
                  return (
                    <div key={p.id} className="proj-card" style={{ position: "relative", background: C, border: `1px solid ${BORDER}`, borderRadius: 10, padding: 18, cursor: "pointer", transition: "border-color 0.15s" }}
                      onClick={() => selectProject(p.id)}>
                      <div style={{ fontSize: 16, color: "#d4cdc4", fontWeight: 600, marginBottom: 8, paddingRight: 18 }}>{p.title}</div>
                      <div style={{ fontSize: 12, color: DIM }}>{books} book{books === 1 ? "" : "s"} · {words.toLocaleString()} words</div>
                      <span title="Delete project" onClick={(e) => { e.stopPropagation(); setShowDeleteProjectId(p.id); }}
                        style={{ position: "absolute", top: 12, right: 12, color: DIM, fontSize: 12, cursor: "pointer", opacity: 0.5, lineHeight: 1 }}>🗑</span>
                    </div>
                  );
                })}
                <div style={{ display: "flex", alignItems: "center", justifyContent: "center", border: `1px dashed ${BORDER}`, borderRadius: 10, padding: 18, cursor: "pointer", color: DIM, fontSize: 13, minHeight: 80 }}
                  onClick={() => { setNewProjectTitle(""); setShowNewProject(true); }}>+ New project</div>
              </div>
            )}
          </div>
        </div>
      ) : (<>
      {/* ── SIDEBAR ── */}
      <div style={S.sidebar(sidebarOpen)}>
        <div style={S.sidebarHeader}>
          <div>
            <div style={{ fontSize: 15, fontWeight: 700, color: "#d4cdc4", letterSpacing: "0.05em" }}>✦ Scribe</div>
            <div style={{ fontSize: 13, color: SUBTEXT, marginTop: 1 }}>draft your story</div>
          </div>
          <button style={{ ...S.panelToggleBtn, border: "none", fontSize: 14, color: DIM }} title="Close sidebar" onClick={() => setSidebarOpen(false)}>✕</button>
        </div>
        <div style={S.scrollArea}>
          {/* PROJECT + BOOKS */}
          <div style={S.sec}>
            <div style={{ ...S.mItem(false), color: DIM, fontSize: 12 }} onClick={goToProjects}>← All projects</div>
            <div style={{ ...S.secLabel, marginTop: 8 }}>{activeProject?.title || "Project"}</div>
            <div style={S.mItem(!activeManuscript)} onClick={goToProjectDashboard}>▦ Dashboard</div>
            {manuscripts.map((m) => (
              <div key={m.id} style={S.mItem(m.id === activeManuscriptId)}
                onClick={() => selectManuscript(m.id)}>
                ✦ {m.title}
              </div>
            ))}
            <div style={{ ...S.mItem(false), color: DIM, fontSize: 12 }} onClick={() => setShowNewManuscript(true)}>+ New book</div>
            <div style={{ ...S.mItem(false), color: DIM, fontSize: 12, opacity: importing ? 0.6 : 1, cursor: importing ? "wait" : "pointer" }} onClick={() => { if (!importing) importManuscript(); }}>{importing ? "⬆ Importing…" : "⬆ Import .docx"}</div>
          </div>

          {activeManuscript && (<>
            {/* DRAFTS */}
            <div style={S.sec}>
              <div style={S.secLabel}>Drafts</div>
              {(activeManuscript.draftOrder || ["draft1"]).map((dKey, idx, arr) => {
                const dr = activeManuscript.drafts[dKey]; if (!dr) return null;
                const isLast = idx === arr.length - 1;
                const canDelete = isLast && arr.length > 1;
                return (
                  <div key={dKey} style={{ ...S.mItem(activeManuscript.activeDraft === dKey), display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                    <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", flex: 1 }} onClick={() => switchDraft(dKey)}>{dr.label}</span>
                    {canDelete && (
                      <span title="Delete this draft" onClick={(e) => { e.stopPropagation(); setShowDeleteDraftModal(true); }}
                        style={{ marginLeft: 6, color: DIM, fontSize: 12, cursor: "pointer", flexShrink: 0, opacity: 0.6, lineHeight: 1 }}>🗑</span>
                    )}
                  </div>
                );
              })}
              {isLatestDraft && <div style={{ ...S.mItem(false), color: DIM, fontSize: 12 }} onClick={() => setShowNewDraftModal(true)}>+ New draft</div>}
            </div>

            {/* STRUCTURE */}
            {structureTree}

            {/* NOTES — sections with files */}
            <div style={S.sec}>
              <div style={S.secLabel}>Notes</div>
              {Object.entries(NOTE_SECTION_DEFAULTS).map(([key, cfg]) => {
                const files = activeManuscript.notes?.[key] || [];
                const expanded = noteSectionExpanded[key] !== false;
                return (
                  <div key={key}>
                    {/* section header */}
                    <div style={{ ...S.treeHdr(0), justifyContent: "space-between" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 5 }} onClick={() => toggleNoteSection(key)}>
                        <span style={{ fontSize: 10, color: DIM }}>{expanded ? "▼" : "▶"}</span>
                        <span style={{ fontSize: 14, color: "#a09890" }}>{cfg.icon} {cfg.label}</span>
                      </div>
                      <span style={{ fontSize: 14, color: DIM, cursor: "pointer", paddingRight: 4, lineHeight: 1 }} onClick={() => addNoteFile(key)} title="Add note">+</span>
                    </div>
                    {/* files */}
                    {expanded && files.map((file) => {
                      const isActive = activeNote?.section === key && activeNote?.fileId === file.id;
                      const isRenaming = renamingNoteId === file.id;
                      return (
                        <div key={file.id} className="note-file-row"
                          style={{ ...S.treeItem(isActive, 1), justifyContent: "space-between", paddingRight: 8 }}
                          onClick={() => { setActiveNote({ section: key, fileId: file.id }); setActiveSceneId(null); }}>
                          {isRenaming ? (
                            <RenameInput
                              initial={file.title}
                              onCommit={(v) => renameNoteFile(key, file.id, v)}
                              onCancel={() => setRenamingNoteId(null)}
                              style={{ background: "transparent", border: "none", outline: "none", color: "#d4cdc4", fontSize: 14, fontFamily: "inherit", width: "100%", padding: 0 }}
                            />
                          ) : (
                            <>
                              <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontSize: 14, flex: 1, cursor: "text" }}
                                onMouseDown={(e) => { if (e.detail === 2) { e.preventDefault(); e.stopPropagation(); window.getSelection?.()?.removeAllRanges?.(); setRenamingNoteId(file.id); } }}
                                title="Double-click to rename">◇ {file.title}</span>
                              <span className="note-file-rename" style={{ display: "flex", gap: 6, opacity: 0, flexShrink: 0, marginLeft: 4 }}>
                                <span style={{ fontSize: 11, color: DIM, cursor: "pointer" }}
                                  onMouseDown={(e) => { e.preventDefault(); e.stopPropagation(); setRenamingNoteId(file.id); }}
                                  title="Rename">✎</span>
                                <span style={{ fontSize: 11, color: DIM, cursor: "pointer" }}
                                  onClick={(e) => { e.stopPropagation(); setDeletingNote({ section: key, fileId: file.id, title: file.title }); }}
                                  title="Delete note">✕</span>
                              </span>
                            </>
                          )}
                        </div>
                      );
                    })}
                    {expanded && <div style={S.addBtn(1)} onClick={() => addNoteFile(key)}><span style={{ fontSize: 10 }}>+</span> add note</div>}
                  </div>
                );
              })}
            </div>

            {/* KILL YOUR DARLINGS */}
            {killedDarlings.length > 0 && (
              <div style={S.sec}>
                <div style={{ ...S.secLabel, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <span>Kill Your Darlings</span>
                  <span title="Clear all" onClick={clearKilledDarlings}
                    style={{ fontSize: 10, cursor: "pointer", fontWeight: 400, letterSpacing: 0, color: DIM, opacity: 0.7 }}>clear all</span>
                </div>
                {killedDarlings.map((item) => (
                  <div key={item.id}
                    style={{ ...S.treeItem(activeKilledDarlingId === item.id, 0), justifyContent: "space-between", paddingRight: 6 }}>
                    <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontSize: 13, flex: 1 }}
                      onClick={() => { setActiveKilledDarlingId(item.id); setActiveSceneId(null); setActiveNote(null); }}>
                      {item.type === "chapter" ? "📄" : "◆"} {item.label}
                    </span>
                    <span title="Permanently delete" onClick={(e) => { e.stopPropagation(); deleteKilledDarling(item.id); }}
                      style={{ fontSize: 10, color: DIM, cursor: "pointer", flexShrink: 0, marginLeft: 4, opacity: 0.6 }}>✕</span>
                  </div>
                ))}
              </div>
            )}
          </>)}
        </div>
      </div>

      {/* ── MAIN ── */}
      <div style={S.main}>
        {!activeManuscript ? (
          /* ── PROJECT DASHBOARD ── */
          <div style={{ flex: 1, overflowY: "auto", padding: "32px 36px" }}>
            {(() => {
              const proj = activeProject;
              const books = proj?.manuscripts || [];
              const selId = dashboardManuscriptId && books.some((b) => b.id === dashboardManuscriptId) ? dashboardManuscriptId : (books[0]?.id || null);
              const selBook = books.find((b) => b.id === selId);
              const selBest = latestDraftWithWords(selBook);
              const selLatest = selBest?.draft || null;
              const stats = draftStructureStats(selLatest);
              const insights = bookInsightRollup(selLatest, extractKnownCharacters(selBook), buildCharacterRegistry(selBook));
              const projWords = projectTotalWords(proj);
              return (<>
                <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4 }}>
                  <button style={{ ...S.panelToggleBtn, fontSize: 12, color: DIM }} onClick={goToProjects}>← Projects</button>
                  {editingProjectTitle ? (
                    <input autoFocus style={{ ...S.input, marginTop: 0, fontSize: 22, fontWeight: 700, width: "auto", flex: 1, maxWidth: 480 }}
                      value={projectTitleDraft} onChange={(e) => setProjectTitleDraft(e.target.value)}
                      onBlur={() => renameProject(proj.id, projectTitleDraft)}
                      onKeyDown={(e) => { if (e.key === "Enter") renameProject(proj.id, projectTitleDraft); if (e.key === "Escape") setEditingProjectTitle(false); }} />
                  ) : (
                    <div style={{ fontSize: 24, fontWeight: 700, color: "#d4cdc4", cursor: "text", display: "flex", alignItems: "center", gap: 8 }}
                      onClick={() => { setProjectTitleDraft(proj?.title || ""); setEditingProjectTitle(true); }} title="Click to rename project">
                      {proj?.title}<span style={{ fontSize: 13, color: DIM, opacity: 0.6 }}>✎</span>
                    </div>
                  )}
                </div>
                <div style={{ fontSize: 13, color: MUTED, marginBottom: 24 }}>{books.length} book{books.length === 1 ? "" : "s"} · {projWords.toLocaleString()} words total</div>

                {books.length === 0 ? (
                  <div style={{ ...S.welcome, padding: "40px 0" }}>
                    <div style={{ fontSize: 32 }}>✦</div>
                    <div style={{ fontSize: 16, color: "#6a6560", fontStyle: "italic" }}>No books in this project yet.</div>
                    <button style={S.btnPrimary} onClick={() => setShowNewManuscript(true)}>Add your first book</button>
                  </div>
                ) : (<>
                  <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))", gap: 12, marginBottom: 32 }}>
                    {books.map((b) => {
                      const lk = b.draftOrder?.[b.draftOrder.length - 1]; const ld = lk ? b.drafts[lk] : null;
                      const best = latestDraftWithWords(b);
                      const w = totalWordsInDraft(best?.draft);
                      const goal = b.goals?.enabled ? b.goals?.manuscriptTarget : null;
                      const isSel = b.id === selId;
                      return (
                        <div key={b.id} className="proj-card" style={{ background: isSel ? ACTIVE_BG : C, border: `1px solid ${isSel ? ACCENT : BORDER}`, borderRadius: 10, padding: 16, cursor: "pointer" }}
                          onClick={() => setDashboardManuscriptId(b.id)} onDoubleClick={() => selectManuscript(b.id)}>
                          <div style={{ fontSize: 15, color: "#d4cdc4", fontWeight: 600, marginBottom: 6 }}>✦ {b.title}</div>
                          <div style={{ fontSize: 12, color: DIM, marginBottom: goal ? 8 : 0 }}>
                            {w.toLocaleString()} words · {ld?.label || "Draft 1"}
                            {best?.draft && best.draft !== ld && <span style={{ fontStyle: "italic" }}> (counts from {best.draft.label})</span>}
                          </div>
                          {goal && (<div>
                            <div style={{ width: "100%", height: 3, background: BORDER, borderRadius: 2, overflow: "hidden", marginBottom: 4 }}>
                              <div style={{ width: `${Math.min(100, w / goal * 100)}%`, height: "100%", background: w >= goal ? "#6abf6a" : ACCENT }} />
                            </div>
                            <div style={{ fontSize: 10, color: DIM }}>{Math.round(w / goal * 100)}% of {goal.toLocaleString()}</div>
                          </div>)}
                          <div style={{ marginTop: 10 }}>
                            <button style={{ ...S.panelToggleBtn, fontSize: 11, color: ACCENT }} onClick={(e) => { e.stopPropagation(); selectManuscript(b.id); }}>Open →</button>
                          </div>
                        </div>
                      );
                    })}
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "center", border: `1px dashed ${BORDER}`, borderRadius: 10, padding: 16, cursor: "pointer", color: DIM, fontSize: 12, minHeight: 90 }}
                      onClick={() => setShowNewManuscript(true)}>+ New book</div>
                  </div>

                  {selBook && insights && (
                    <div style={{ marginBottom: 28 }}>
                      <div style={{ fontSize: 13, color: SUBTEXT, fontWeight: 600, marginBottom: 12 }}>{selBook.title} — prose insights<span style={{ color: DIM, fontWeight: 400 }}>{selLatest?.label ? ` · ${selLatest.label}` : ""}</span></div>
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(150px, 1fr))", gap: 10 }}>
                        {[
                          { label: "Adverbs (-ly)", val: `${insights.adverbPct.toFixed(1)}%`, sub: `${insights.adverbCount.toLocaleString()} total`, color: INSIGHT_COLORS.adverb },
                          { label: "Passive voice", val: `${insights.passivePct.toFixed(0)}%`, sub: `${insights.passiveCount.toLocaleString()} sentences`, color: INSIGHT_COLORS.passive },
                          { label: "Dialogue", val: `${insights.dialoguePct.toFixed(0)}%`, sub: `${insights.dialogueWords.toLocaleString()} vs ${insights.narrationWords.toLocaleString()} narr.`, color: INSIGHT_COLORS.dialogue },
                          { label: "Avg sentence", val: `${insights.avgSentence.toFixed(1)}`, sub: `σ ${insights.stdevSentence.toFixed(1)} words`, color: INSIGHT_COLORS.long },
                        ].map((m) => (
                          <div key={m.label} style={{ background: C, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "12px 14px" }}>
                            <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 6 }}>
                              <span style={{ width: 8, height: 8, borderRadius: 2, background: m.color }} />
                              <span style={{ fontSize: 11, color: DIM, textTransform: "uppercase", letterSpacing: "0.06em" }}>{m.label}</span>
                            </div>
                            <div style={{ fontSize: 22, color: "#d4cdc4", fontWeight: 600, fontVariantNumeric: "tabular-nums" }}>{m.val}</div>
                            <div style={{ fontSize: 11, color: DIM, marginTop: 2 }}>{m.sub}</div>
                          </div>
                        ))}
                      </div>
                      {insights.characters.length > 0 && (
                        <div style={{ marginTop: 14 }}>
                          <div style={{ fontSize: 11, color: DIM, textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 8 }}>Character presence</div>
                          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
                            {insights.characters.slice(0, 14).map((ch) => (
                              <div key={ch.low} style={{ display: "flex", alignItems: "center", gap: 6, background: C, border: `1px solid ${BORDER}`, borderRadius: 14, padding: "4px 11px" }}>
                                <span style={{ width: 7, height: 7, borderRadius: "50%", background: INSIGHT_COLORS.character }} />
                                <span style={{ fontSize: 12, color: "#d4cdc4" }}>{ch.name}</span>
                                <span style={{ fontSize: 11, color: DIM, fontVariantNumeric: "tabular-nums" }}>{ch.count}×</span>
                              </div>
                            ))}
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  {selBook && (<div>
                    <div style={{ fontSize: 13, color: SUBTEXT, fontWeight: 600, marginBottom: 4 }}>{selBook.title} — structure</div>
                    <div style={{ fontSize: 12, color: DIM, marginBottom: 14 }}>{stats.acts} act{stats.acts === 1 ? "" : "s"} · {stats.chapters} chapter{stats.chapters === 1 ? "" : "s"} · {stats.scenes} scene{stats.scenes === 1 ? "" : "s"} · {stats.words.toLocaleString()} words</div>
                    <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                      {stats.actRows.map((act) => (
                        <div key={act.id} style={{ background: C, border: `1px solid ${BORDER}`, borderRadius: 8, padding: "10px 14px" }}>
                          <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, color: "#d4cdc4", fontWeight: 600 }}>
                            <span>{act.title}</span><span style={{ color: DIM, fontWeight: 400 }}>{act.words.toLocaleString()} w</span>
                          </div>
                          {act.chapters.map((ch) => (
                            <div key={ch.id} style={{ marginTop: 6, paddingLeft: 10, borderLeft: `1px solid ${BORDER}` }}>
                              <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: SUBTEXT }}>
                                <span>{ch.title}</span><span style={{ color: DIM }}>{ch.words.toLocaleString()} w</span>
                              </div>
                              {ch.scenes.map((s) => (
                                <div key={s.id} style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: DIM, paddingLeft: 10, marginTop: 2, gap: 12 }}>
                                  <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{s.title}</span><span style={{ flexShrink: 0 }}>{s.words.toLocaleString()}</span>
                                </div>
                              ))}
                            </div>
                          ))}
                        </div>
                      ))}
                    </div>
                  </div>)}
                </>)}
              </>);
            })()}
          </div>
        ) : (<>
          {/* TOOLBAR */}
          {/* When the sidebar is collapsed on macOS, the toolbar starts at the window's
              left edge and the ☰ toggle lands under the traffic-light buttons — pad it clear. */}
          <div style={(!sidebarOpen && IS_MAC) ? { ...S.toolbar, paddingLeft: 84 } : S.toolbar}>
            {/* left panel toggle */}
            <button style={S.panelToggleBtn} onClick={() => setSidebarOpen((v) => !v)} title={sidebarOpen ? "Hide sidebar" : "Show sidebar"}>
              <span style={{ fontSize: 13 }}>☰</span>
            </button>
            <div style={{ width: 1, height: 16, background: BORDER, flexShrink: 0 }} />
            <div style={{ fontSize: 14, color: "#d4cdc4", fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{activeManuscript.title}</div>
            {activeDraft && <div style={S.badge(activeDraft.draftType)}>{activeDraft.label}</div>}
            {prevDraft && <div style={{ fontSize: 11, color: DIM, fontStyle: "italic", whiteSpace: "nowrap" }}>based on {prevDraft.label}</div>}
            <div style={{ flex: 1 }} />
            <div style={{ fontSize: 11, color: saveStatus === "saving" ? SUBTEXT : DIM, whiteSpace: "nowrap", transition: "color 0.3s" }}>
              {saveStatus === "saving" ? "Saving…" : "✓ Saved"}
            </div>
            <div style={{ width: 1, height: 16, background: BORDER, flexShrink: 0 }} />
            <div style={{ fontSize: 12, color: DIM, whiteSpace: "nowrap" }}>{totalWords.toLocaleString()} words</div>
            <div style={{ width: 1, height: 16, background: BORDER, flexShrink: 0 }} />
            {/* online indicator */}
            <div title={isOnline ? "Online — AI features active" : "Offline — AI features unavailable"}
              style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: isOnline ? "#6abf6a" : "#7a5050", whiteSpace: "nowrap" }}>
              <span style={{ width: 6, height: 6, borderRadius: "50%", background: isOnline ? "#6abf6a" : "#7a5050", display: "inline-block" }} />
              {isOnline ? "online" : "offline"}
            </div>
            {/* export button */}
            {activeManuscript?.activeDraft && (
              <button style={{ ...S.panelToggleBtn, color: exportingDraft ? DIM : "#9a9288" }}
                onClick={() => exportToDocx(activeManuscript.activeDraft)}
                disabled={exportingDraft}
                title="Export current draft as Word document">
                {exportingDraft ? "exporting…" : "⬇ Export .docx"}
              </button>
            )}
            {/* Goals */}
            {activeManuscript && (
              <button style={{ ...S.panelToggleBtn, color: goalsEnabled ? ACCENT : DIM }}
                onClick={() => { setGoalsForm({ enabled: activeManuscript.goals?.enabled || false, manuscriptTarget: activeManuscript.goals?.manuscriptTarget || "", dailyTarget: activeManuscript.goals?.dailyTarget || "" }); setShowGoalsModal(true); }}
                title="Word count goals">◎ Goals</button>
            )}
            {/* Find & Replace */}
            <button style={{ ...S.panelToggleBtn, color: showFind ? ACCENT : DIM }} onClick={() => setShowFind((v) => !v)} title="Find & Replace (⌘F)">
              ⌕ Find
            </button>
            {/* Scene version history */}
            {activeScene && (
              <button style={{ ...S.panelToggleBtn, color: showHistory ? ACCENT : DIM }}
                onClick={() => setShowHistory(true)}
                title="Version history for this scene">
                🕘 History{activeScene.snapshots?.length ? ` (${activeScene.snapshots.length})` : ""}
              </button>
            )}
            {/* API key button (Electron only) */}
            {IS_ELECTRON && (
              <button style={{ ...S.panelToggleBtn, color: apiKey ? DIM : "#bf6a6a" }}
                onClick={() => { setApiKeyInput(apiKey); setShowApiKeyModal(true); }}
                title={apiKey ? "API key configured" : "Add API key to enable AI features"}>
                {apiKey ? "🔑" : "🔑 Add key"}
              </button>
            )}
            {/* Restore from backup (Electron only) */}
            {IS_ELECTRON && (
              <button style={{ ...S.panelToggleBtn, color: DIM }}
                onClick={openBackupsModal}
                title="Restore your manuscripts from an automatic daily backup">
                ⟲ Backups
              </button>
            )}
            <div style={{ width: 1, height: 16, background: BORDER, flexShrink: 0 }} />
            {/* right panel toggle */}
            <button style={S.panelToggleBtn} onClick={() => setRightPanelOpen((v) => !v)} title={rightPanelOpen ? "Hide panel" : "Show panel"}>
              <span style={{ fontSize: 12 }}>{rightPanelOpen ? "▶▶" : "◀◀"}</span>
            </button>
          </div>

          {/* GOALS PROGRESS BAR */}
          {goalsEnabled && (manuscriptGoalTarget || dailyGoalTarget) && (
            <div style={{ background: CB, borderBottom: `1px solid ${BORDER}`, padding: "7px 20px", display: "flex", gap: 28, alignItems: "center", flexShrink: 0, flexWrap: "wrap" }}>
              {manuscriptGoalTarget && (
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 11, color: DIM, whiteSpace: "nowrap" }}>Manuscript</span>
                  <div style={{ width: 110, height: 3, background: BORDER, borderRadius: 2, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(100, latestDraftWords / manuscriptGoalTarget * 100)}%`, height: "100%", background: latestDraftWords >= manuscriptGoalTarget ? "#6abf6a" : ACCENT, borderRadius: 2, transition: "width 0.4s ease" }} />
                  </div>
                  <span style={{ fontSize: 11, color: SUBTEXT, whiteSpace: "nowrap" }}>
                    {latestDraftWords.toLocaleString()} / {manuscriptGoalTarget.toLocaleString()}
                  </span>
                </div>
              )}
              {dailyGoalTarget && (
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 11, color: DIM, whiteSpace: "nowrap" }}>Today</span>
                  <div style={{ width: 90, height: 3, background: BORDER, borderRadius: 2, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(100, todayGoalWords / dailyGoalTarget * 100)}%`, height: "100%", background: todayGoalWords >= dailyGoalTarget ? "#6abf6a" : ACCENT, borderRadius: 2, transition: "width 0.4s ease" }} />
                  </div>
                  <span style={{ fontSize: 11, color: SUBTEXT, whiteSpace: "nowrap" }}>
                    {todayGoalWords.toLocaleString()} / {dailyGoalTarget.toLocaleString()} today
                  </span>
                </div>
              )}
            </div>
          )}

          {/* FIND & REPLACE BAR */}
          {showFind && (
            <div style={{ background: CB, borderBottom: `1px solid ${BORDER}`, padding: "8px 16px", display: "flex", flexDirection: "column", gap: 6, flexShrink: 0 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <input ref={findInputRef} value={findQuery} onChange={(e) => setFindQuery(e.target.value)}
                  onKeyDown={(e) => { if (e.key === "Enter") navigateFind(e.shiftKey ? -1 : 1); if (e.key === "Escape") setShowFind(false); }}
                  placeholder="Find…" style={{ ...S.input, flex: 1, padding: "5px 10px", fontSize: 13, marginTop: 0 }} />
                <span style={{ fontSize: 12, color: DIM, minWidth: 70, textAlign: "center", flexShrink: 0 }}>
                  {findQuery ? (findMatches.length === 0 ? "No results" : `${Math.min(findMatchIndex + 1, findMatches.length)} of ${findMatches.length}`) : ""}
                </span>
                <button style={{ ...S.btnGhost, padding: "4px 10px", fontSize: 13 }} onClick={() => navigateFind(-1)} disabled={!findMatches.length} title="Previous (Shift+Enter)">↑</button>
                <button style={{ ...S.btnGhost, padding: "4px 10px", fontSize: 13 }} onClick={() => navigateFind(1)} disabled={!findMatches.length} title="Next (Enter)">↓</button>
                <button style={{ ...S.btnGhost, padding: "4px 10px", fontSize: 11, color: showReplaceRow ? ACCENT : DIM, borderColor: showReplaceRow ? ACCENT : BORDER }} onClick={() => setShowReplaceRow((v) => !v)}>Replace</button>
                <button style={{ ...S.btnGhost, padding: "4px 10px", fontSize: 12 }} onClick={() => setShowFind(false)}>✕</button>
              </div>
              {showReplaceRow && (
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <input value={replaceQuery} onChange={(e) => setReplaceQuery(e.target.value)}
                    onKeyDown={(e) => { if (e.key === "Enter") replaceCurrentMatch(); }}
                    placeholder="Replace with…" style={{ ...S.input, flex: 1, padding: "5px 10px", fontSize: 13, marginTop: 0 }} />
                  <button style={{ ...S.btnGhost, padding: "4px 12px", fontSize: 11 }} onClick={replaceCurrentMatch} disabled={!findMatches.length}>Replace</button>
                  <button style={{ ...S.btnGhost, padding: "4px 12px", fontSize: 11 }} onClick={replaceAllMatches} disabled={!findMatches.length}>Replace All</button>
                </div>
              )}
            </div>
          )}

          {/* MAIN CONTENT */}
          {isStructureView && activeStructureView && activeDraft ? (() => {
            const svAct = activeDraft.acts.find((a) => a.id === activeStructureView.actId);
            const chapters = activeStructureView.type === "act"
              ? (svAct?.chapters || [])
              : (svAct?.chapters.filter((c) => c.id === activeStructureView.chapterId) || []);
            const breadcrumb = activeStructureView.type === "act" ? svAct?.title : `${svAct?.title} › ${svAct?.chapters.find((c) => c.id === activeStructureView.chapterId)?.title}`;
            return (
              <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden" }}>
                <div style={{ padding: "20px 40px 12px", borderBottom: `1px solid ${BORDER}`, flexShrink: 0 }}>
                  <span style={{ fontSize: 11, color: DIM, textTransform: "uppercase", letterSpacing: "0.1em" }}>{breadcrumb}</span>
                </div>
                <div style={{ flex: 1, overflowY: "auto", padding: "0 40px 60px" }}>
                  {chapters.map((ch, chIdx) => {
                    const chapterNum = activeStructureView.type === "act"
                      ? chIdx + 1
                      : (svAct?.chapters.indexOf(ch) ?? 0) + 1;
                    return (
                      <div key={ch.id}>
                        {(activeStructureView.type === "act" && chIdx > 0) && (
                          <div style={{ height: "35vh" }} />
                        )}
                        {activeStructureView.type === "act" && (
                          <div style={{ textAlign: "center", fontSize: 18, fontWeight: 700, letterSpacing: "0.2em", color: TEXT, textTransform: "uppercase", padding: "60px 0 40px", fontFamily: "'Georgia', serif" }}>
                            Chapter {chapterNum}
                          </div>
                        )}
                        {ch.scenes.map((sc, scIdx) => (
                          <div key={sc.id}>
                            {scIdx > 0 && (
                              <div style={{ textAlign: "center", color: MUTED, fontSize: 16, margin: "36px 0", letterSpacing: "0.3em" }}>* * *</div>
                            )}
                            <div
                              className="scribe-structure-html"
                              style={{ fontSize: 16, lineHeight: 1.8, color: TEXT, fontFamily: "'Georgia', serif" }}
                              dangerouslySetInnerHTML={{ __html: plainTextToHtml(sc.content || "") }}
                            />
                          </div>
                        ))}
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })() : isKydView && activeKilledDarling ? (
            <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden", padding: "20px 40px 20px" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 16, borderBottom: `1px solid ${BORDER}`, paddingBottom: 12, flexWrap: "wrap" }}>
                <span style={{ fontSize: 11, color: DIM, textTransform: "uppercase", letterSpacing: "0.1em", whiteSpace: "nowrap" }}>✦ Kill Your Darlings</span>
                <span style={{ color: BORDER }}>›</span>
                <span style={{ fontSize: 14, color: SUBTEXT, flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{activeKilledDarling.label}</span>
                <button style={{ ...S.btnGhost, fontSize: 12, padding: "4px 12px", color: "#8a4040", borderColor: "#5a2f2f" }}
                  onClick={() => deleteKilledDarling(activeKilledDarling.id)}>Permanently delete</button>
              </div>
              {activeKilledDarling.type === "scene" ? (
                <div style={{ ...S.notesArea, color: SUBTEXT, cursor: "default", overflowY: "auto", whiteSpace: "pre-wrap" }}>
                  {activeKilledDarling.content || "(empty scene)"}
                </div>
              ) : (
                <div style={{ overflow: "auto", flex: 1 }}>
                  {(activeKilledDarling.scenes || []).map((sc, i) => (
                    <div key={sc.id} style={{ marginBottom: 28 }}>
                      <div style={{ fontSize: 11, color: DIM, marginBottom: 8, textTransform: "uppercase", letterSpacing: "0.08em" }}>
                        Scene {i + 1} — {sc.title}
                      </div>
                      <div style={{ fontSize: 15, color: SUBTEXT, lineHeight: 1.8, fontFamily: "'Georgia', serif", whiteSpace: "pre-wrap" }}>
                        {sc.content || "(empty)"}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          ) : isNotesView && activeNoteFile ? (
            <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden", padding: "20px 40px 20px" }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 16, borderBottom: `1px solid ${BORDER}`, paddingBottom: 12 }}>
                <span style={{ fontSize: 11, color: DIM, textTransform: "uppercase", letterSpacing: "0.1em" }}>
                  {NOTE_SECTION_DEFAULTS[activeNote.section]?.icon} {NOTE_SECTION_DEFAULTS[activeNote.section]?.label}
                </span>
                <span style={{ color: BORDER }}>›</span>
                {renamingNoteId === activeNoteFile.id ? (
                  <RenameInput
                    initial={activeNoteFile.title}
                    onCommit={(v) => renameNoteFile(activeNote.section, activeNoteFile.id, v)}
                    onCancel={() => setRenamingNoteId(null)}
                    style={{ background: "transparent", border: "none", borderBottom: `1px solid ${ACCENT}`, outline: "none", color: "#d4cdc4", fontSize: 15, fontFamily: "inherit", padding: "0 0 2px" }} />
                ) : (
                  <span style={{ fontSize: 15, color: "#d4cdc4", cursor: "text" }}
                    onMouseDown={(e) => { if (e.detail === 2) { e.preventDefault(); window.getSelection?.()?.removeAllRanges?.(); setRenamingNoteId(activeNoteFile.id); } }}>
                    {activeNoteFile.title}
                  </span>
                )}
                <span style={{ fontSize: 11, color: DIM, marginLeft: 2, cursor: "pointer" }}
                  onMouseDown={(e) => { e.preventDefault(); setRenamingNoteId(activeNoteFile.id); }}
                  title="Rename">✎</span>
                <span style={{ fontSize: 11, color: DIM, marginLeft: "auto", cursor: "pointer" }}
                  onClick={() => setDeletingNote({ section: activeNote.section, fileId: activeNoteFile.id, title: activeNoteFile.title })}
                  title="Delete note">🗑 Delete</span>
              </div>
              <textarea
                style={S.notesArea}
                value={activeNoteFile.content}
                onChange={(e) => updateNoteFile(activeNote.section, activeNoteFile.id, e.target.value)}
                spellCheck={false}
                placeholder="Start writing your note…"
              />
            </div>
          ) : activeScene ? (
            /* EDITOR */
            <div style={S.editorArea}>
              <div style={S.editorMain}>
                {isRewriteMode && (
                  <RewriteSummaryBox
                    sceneId={activeSceneId}
                    sourceLabel={prevDraft?.label || "Previous draft"}
                    text={savedSummary?.text || ""}
                    loading={!!activeSummaryStatus?.loading}
                    message={rewriteSummaryMessage()}
                    stale={!!savedSummary && savedSummary.sourceHash !== summarySourceHash}
                    canGenerate={canSummarize}
                    collapsed={summaryCollapsed}
                    onToggle={onToggleSummary}
                    onGenerate={onGenerateSummary}
                  />
                )}
                <SceneEditor
                  sceneId={activeSceneId}
                  content={activeScene.content || ""}
                  onChange={handleContentChange}
                  isDraft1={isDraft1}
                  placeholder={
                    isDraft1 ? "Start writing. Don't think. Don't delete. Just go."
                      : isRewriteMode ? `Rewrite this scene fresh — ${prevDraft?.label || "previous draft"} summary is above.`
                        : "Edit your draft. Check the suggestions panel →"
                  }
                  onEditorReady={(ed) => { tiptapEditorRef.current = ed; }}
                  enableOpenerAnalysis={isEditMode}
                  openerHighlightOn={openerHighlightOn}
                  onOpenerStats={setOpenerStats}
                  onToggleOpenerHighlight={() => setOpenerHighlightOn((v) => !v)}
                  enableCrutchAnalysis={isEditMode}
                  crutchHighlightOn={crutchHighlightOn}
                  selectedCrutchId={selectedCrutchId}
                  personalCrutchWords={personalCrutchWords}
                  dismissedCrutch={dismissedCrutch}
                  onCrutchStats={setCrutchStats}
                  onToggleCrutchHighlight={() => setCrutchHighlightOn((v) => !v)}
                  enableInsightAnalysis={isEditMode}
                  selectedInsight={selectedInsight}
                  knownCharacters={knownCharacters}
                  characterRegistry={characterRegistry}
                  onInsightStats={setInsightStats}
                />
              </div>

              {/* RIGHT PANEL */}
              <div style={S.rightPanel(rightPanelOpen)}>
                {rightPanelOpen && (<>
                  <SceneGoalsPanel
                    key={activeSceneId}
                    goals={activeManuscript.sceneGoals?.[activeSceneId]}
                    onChange={(key, value) => updateSceneGoal(activeSceneId, key, value)}
                    compare={compareGoals}
                    guess={activeGoalGuess}
                    originalLabel={originalScene?.label || "the original"}
                    stale={!!activeGoalGuess && !!originalHash && activeGoalGuess.sourceHash !== originalHash}
                    loading={!!activeGoalStatus?.loading}
                    message={sceneGoalMessage()}
                    canRead={canReadGoals && !!(activeGoalGuess || activeGoalStatus?.error)}
                    onRead={() => readSceneGoals(activeManuscript.id, activeSceneId, originalScene)}
                  />
                  {(isDraft1 || isRewriteMode) && (
                    <div style={S.wordsWorthWrap(wordsWorthShaking)}>
                      {/* header */}
                      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
                        <span style={{ fontSize: 24 }}>
                          {wordsWorthWriting ? "✍️" : wordsToday > 1000 ? "🤩" : wordsToday > 500 ? "😄" : wordsToday > 100 ? "🙂" : "📎"}
                        </span>
                        <div>
                          <div style={{ fontSize: 13, color: ACCENT, fontWeight: 600 }}>Wordsworth</div>
                          <div style={{ fontSize: 12, color: SUBTEXT }}>your very bad writing assistant</div>
                        </div>
                      </div>

                      {/* message */}
                      <div style={{ fontSize: 14, color: "#d4cdc4", lineHeight: 1.5, marginBottom: 10 }}>{wordsWorthMessage}</div>

                      {/* streamed draft preview */}
                      {(wordsWorthDraft || wordsWorthWriting) && (
                        <div style={{ background: "#121110", border: "1px solid #3a3830", borderRadius: 6, padding: 10, marginBottom: 10 }}>
                          <div style={{ fontSize: 10, color: "#b0a898", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6 }}>
                            {wordsWorthWriting ? "✦ writing…" : "✦ wordsworth's contribution"}
                          </div>
                          <div style={{ fontSize: 14, color: "#d4cdc4", lineHeight: 1.6, fontFamily: "'Georgia', serif", fontStyle: "italic", minHeight: 40 }}>
                            {wordsWorthDraft}{wordsWorthWriting && <span style={{ opacity: 0.5 }}>▌</span>}
                          </div>
                          {!wordsWorthWriting && wordsWorthDraft && (
                            <div style={{ display: "flex", gap: 6, marginTop: 10 }}>
                              <button
                                style={{ flex: 1, padding: "5px 0", fontSize: 11, background: "#1a2a1a", border: "1px solid #2a4a2a", borderRadius: 4, color: "#6abf6a", cursor: "pointer", fontFamily: "inherit" }}
                                onClick={insertWordsWorthDraft}>
                                Insert ↓
                              </button>
                              <button
                                style={{ flex: 1, padding: "5px 0", fontSize: 11, background: "transparent", border: "1px solid #3a2a2a", borderRadius: 4, color: "#7a5050", cursor: "pointer", fontFamily: "inherit" }}
                                onClick={discardWordsWorthDraft}>
                                Discard
                              </button>
                            </div>
                          )}
                        </div>
                      )}

                      {/* write buttons — hide while streaming or while draft is pending */}
                      {!wordsWorthWriting && !wordsWorthDraft && (
                        <div style={{ display: "flex", flexDirection: "column", gap: 5, marginBottom: 8 }}>
                          <div style={{ fontSize: 12, color: SUBTEXT, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 2 }}>Let Wordsworth write:</div>
                          <button
                            style={{ padding: "6px 10px", fontSize: 13, background: "#1a1917", border: "1px solid #3a3830", borderRadius: 4, color: "#b0a898", cursor: "pointer", fontFamily: "inherit", textAlign: "left" }}
                            onClick={() => wordsWorthWrite("sentence_finish")}
                            disabled={!activeScene?.content?.trim()}>
                            ✦ Finish my sentence
                          </button>
                          <button
                            style={{ padding: "6px 10px", fontSize: 13, background: "#1a1917", border: "1px solid #3a3830", borderRadius: 4, color: "#b0a898", cursor: "pointer", fontFamily: "inherit", textAlign: "left" }}
                            onClick={() => wordsWorthWrite("sentence")}>
                            ✦ Write a sentence
                          </button>
                          <button
                            style={{ padding: "6px 10px", fontSize: 13, background: "#1a1917", border: "1px solid #3a3830", borderRadius: 4, color: "#b0a898", cursor: "pointer", fontFamily: "inherit", textAlign: "left" }}
                            onClick={() => wordsWorthWrite("paragraph")}>
                            ✦ Write a paragraph
                          </button>
                        </div>
                      )}

                      {/* suggestion link */}
                      {!wordsWorthWriting && !wordsWorthDraft && (
                        <div style={{ fontSize: 13, color: SUBTEXT, cursor: "pointer", textDecoration: "underline" }}
                          onClick={() => setWordsWorthMessage(WORDSWORTH_SUGGESTIONS[Math.floor(Math.random() * WORDSWORTH_SUGGESTIONS.length)])}>
                          Get a (non-writing) suggestion
                        </div>
                      )}
                    </div>
                  )}
                  <div style={S.statsRow}>
                    <div style={S.statBox}><span style={S.statNum}>{wordsToday.toLocaleString()}</span><span style={S.statLabel}>today</span></div>
                    <div style={S.statBox}><span style={S.statNum}>{(activeScene.wordCount || 0).toLocaleString()}</span><span style={S.statLabel}>scene</span></div>
                  </div>
                  {isEditMode && (
                    <OpenerStatsPanel
                      stats={openerStats}
                      highlightOn={openerHighlightOn}
                      onToggle={toggleOpenerHighlight}
                      onClusterClick={onOpenerClusterClick}
                    />
                  )}
                  {isEditMode && (
                    <CrutchWordsPanel
                      stats={crutchStats}
                      highlightOn={crutchHighlightOn}
                      onToggle={toggleCrutchHighlight}
                      selectedId={selectedCrutchId}
                      onSelect={setSelectedCrutchId}
                      onDismiss={onDismissCrutch}
                      personalWords={personalCrutchWords}
                      onAddPersonal={onAddPersonalCrutch}
                      onRemovePersonal={onRemovePersonalCrutch}
                      inputValue={crutchInput}
                      onInputChange={setCrutchInput}
                    />
                  )}
                  {isEditMode && (
                    <InsightsPanel
                      stats={insightStats}
                      selected={selectedInsight}
                      onSelect={setSelectedInsight}
                      onOpenNote={onOpenCharacterNote}
                      onCreateNote={onCreateCharacterNote}
                    />
                  )}
                  {isEditMode && (
                    <div>
                      <div style={{ fontSize: 13, color: "#6a9abf", fontWeight: 600, marginBottom: 8, textTransform: "uppercase", letterSpacing: "0.08em" }}>✦ Edit suggestions</div>
                      {aiLoading && <div style={{ fontSize: 13, color: SUBTEXT, fontStyle: "italic" }}>Analyzing your draft…</div>}
                      {aiSuggestions.map((s, i) => {
                        const clickable = !!s.original;
                        return (
                          <div key={i}
                            onClick={clickable ? () => scrollToSuggestion(s.original) : undefined}
                            title={clickable ? "Jump to this passage" : undefined}
                            style={{ ...S.sugCard(s.type), cursor: clickable ? "pointer" : "default" }}>
                            <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 4 }}>
                              <span style={{ fontSize: 11, color: SUBTEXT, textTransform: "uppercase", letterSpacing: "0.08em" }}>{s.type}</span>
                              {clickable && <span style={{ marginLeft: "auto", fontSize: 12, color: "#8a8278", flexShrink: 0 }}>→</span>}
                            </div>
                            {s.original && <div style={{ marginBottom: 4 }}><span style={{ color: "#bf6a6a", fontSize: 13 }}>"{s.original}"</span><span style={{ color: SUBTEXT, fontSize: 13 }}> → </span><span style={{ color: "#6abf6a", fontSize: 13 }}>"{s.suggestion}"</span></div>}
                            <div style={{ color: "#8a8278", fontSize: 13, lineHeight: 1.5 }}>{s.explanation || s.text}</div>
                          </div>
                        );
                      })}
                      {!aiLoading && aiSuggestions.length === 0 && <button style={{ ...S.btnGhost, fontSize: 12, padding: "6px 14px", width: "100%" }} onClick={() => loadAiSuggestions(activeScene.content)}>Analyze scene</button>}
                      {!aiLoading && aiSuggestions.length > 0 && <button style={{ ...S.btnGhost, fontSize: 11, padding: "5px 12px", width: "100%", marginTop: 4 }} onClick={() => loadAiSuggestions(activeScene.content)}>Refresh suggestions</button>}
                    </div>
                  )}
                  {isDraft1 && (
                    <div style={{ marginTop: 16, padding: 10, background: CB, borderRadius: 6, border: `1px solid ${BORDER}` }}>
                      <div style={{ fontSize: 12, color: SUBTEXT, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 4 }}>Draft 1 rules</div>
                      <div style={{ fontSize: 13, color: SUBTEXT, lineHeight: 1.6 }}>Words written &gt;12 hours ago are locked. Draft 1's only goal: finish it. 🔒</div>
                    </div>
                  )}
                  {!isDraft1 && prevDraft && (
                    <div style={{ marginTop: 16, padding: 10, background: CB, borderRadius: 6, border: `1px solid ${BORDER}` }}>
                      <div style={{ fontSize: 10, color: DIM, textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 4 }}>Based on</div>
                      <div style={{ fontSize: 11, color: MUTED, lineHeight: 1.6, cursor: "pointer", textDecoration: "underline" }} onClick={() => switchDraft(prevDraftKey)}>← {prevDraft.label}</div>
                    </div>
                  )}
                </>)}
              </div>
            </div>
          ) : (
            <div style={S.welcome}>
              <div style={{ fontSize: 32 }}>{isDraft1 ? "✍️" : isRewriteMode ? "🔄" : "✏️"}</div>
              <div style={{ fontSize: 16, color: "#6a6560", fontStyle: "italic" }}>
                {isDraft1 ? "Select a scene to start writing" : isRewriteMode ? `Select a scene to rewrite (based on ${prevDraft?.label || "previous draft"})` : "Select a scene to edit"}
              </div>
              {isDraft1 && <div style={{ fontSize: 12, color: DIM, maxWidth: 300, textAlign: "center", lineHeight: 1.7 }}>Remember: Draft 1 just needs to exist. Not good. Good comes later.</div>}
            </div>
          )}
        </>)}
      </div>
      </>)}

      {/* ── MODALS ── */}
      {showNewProject && (
        <div style={S.overlay} onClick={() => setShowNewProject(false)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 4, fontWeight: 600 }}>New Project</div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 16, lineHeight: 1.6 }}>A project holds one or more books — perfect for a standalone novel or a whole series.</div>
            <label style={{ fontSize: 13, color: "#6a6560" }}>Project name</label>
            <input style={S.input} value={newProjectTitle} onChange={(e) => setNewProjectTitle(e.target.value)}
              placeholder="e.g. The Ember Cycle" autoFocus onKeyDown={(e) => e.key === "Enter" && createProject()} />
            <div style={{ display: "flex", gap: 8, marginTop: 20, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setShowNewProject(false)}>Cancel</button>
              <button style={S.btnPrimary} onClick={createProject}>Create project</button>
            </div>
          </div>
        </div>
      )}

      {showDeleteProjectId && (() => {
        const proj = (data.projects || []).find((p) => p.id === showDeleteProjectId);
        const books = proj?.manuscripts?.length || 0;
        return (
          <div style={S.overlay} onClick={() => setShowDeleteProjectId(null)}>
            <div style={S.modal} onClick={(e) => e.stopPropagation()}>
              <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 8, fontWeight: 600 }}>Delete {proj?.title}?</div>
              <div style={{ fontSize: 13, color: MUTED, marginBottom: 24, lineHeight: 1.6 }}>
                This permanently deletes the project and its {books} book{books === 1 ? "" : "s"}. This cannot be undone.
              </div>
              <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
                <button style={S.btnGhost} onClick={() => setShowDeleteProjectId(null)}>Cancel</button>
                <button style={{ ...S.btnPrimary, background: "#7a3030" }} onClick={() => deleteProject(showDeleteProjectId)}>Delete project</button>
              </div>
            </div>
          </div>
        );
      })()}

      {showNewManuscript && (
        <div style={S.overlay} onClick={() => setShowNewManuscript(false)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 16, fontWeight: 600 }}>New Book</div>
            <label style={{ fontSize: 13, color: "#6a6560" }}>Title</label>
            <input style={S.input} value={newManuscriptTitle} onChange={(e) => setNewManuscriptTitle(e.target.value)}
              placeholder="e.g. Fate's Beginning" autoFocus onKeyDown={(e) => e.key === "Enter" && createManuscript()} />
            <div style={{ display: "flex", gap: 8, marginTop: 20, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setShowNewManuscript(false)}>Cancel</button>
              <button style={S.btnPrimary} onClick={createManuscript}>Create</button>
            </div>
            <div style={{ marginTop: 16, paddingTop: 14, borderTop: `1px solid ${BORDER}`, textAlign: "center" }}>
              <span style={{ fontSize: 12, color: DIM }}>Already have a draft elsewhere? </span>
              <span style={{ fontSize: 12, color: ACCENT, cursor: importing ? "wait" : "pointer", textDecoration: "underline" }}
                onClick={() => { if (!importing) importManuscript(); }}>
                {importing ? "Importing…" : "Import a .docx"}
              </span>
            </div>
          </div>
        </div>
      )}

      {importMessage && (
        <div style={{ position: "fixed", bottom: 24, left: "50%", transform: "translateX(-50%)", zIndex: 1000,
          background: "#241c14", border: "1px solid #3a2e1c", color: "#e8d8c0", borderRadius: 8,
          padding: "10px 18px", fontSize: 13, boxShadow: "0 6px 24px rgba(0,0,0,0.45)", maxWidth: "80vw" }}
          onClick={() => setImportMessage("")}>
          {importMessage}
        </div>
      )}

      {showGoalsModal && activeManuscript && (
        <div style={S.overlay} onClick={() => setShowGoalsModal(false)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 4, fontWeight: 600 }}>Word Count Goals</div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 20, lineHeight: 1.6 }}>Set targets for <span style={{ color: SUBTEXT }}>{activeManuscript.title}</span>.</div>

            {/* Enable toggle */}
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 20 }}>
              <div style={{ width: 36, height: 20, borderRadius: 10, background: goalsForm.enabled ? ACCENT : BORDER, cursor: "pointer", position: "relative", transition: "background 0.2s", flexShrink: 0 }}
                onClick={() => setGoalsForm((f) => ({ ...f, enabled: !f.enabled }))}>
                <div style={{ position: "absolute", top: 3, left: goalsForm.enabled ? 19 : 3, width: 14, height: 14, borderRadius: "50%", background: "#fff", transition: "left 0.2s" }} />
              </div>
              <span style={{ fontSize: 13, color: goalsForm.enabled ? TEXT : DIM }}>Enable goals for this manuscript</span>
            </div>

            {goalsForm.enabled && (<>
              {/* Manuscript target */}
              <div style={{ marginBottom: 16 }}>
                <label style={{ fontSize: 12, color: SUBTEXT, display: "block", marginBottom: 6 }}>Manuscript length goal (words)</label>
                <input type="number" min="0" placeholder="e.g. 100000"
                  value={goalsForm.manuscriptTarget}
                  onChange={(e) => setGoalsForm((f) => ({ ...f, manuscriptTarget: e.target.value }))}
                  style={S.input} />
                {manuscriptGoalTarget && (
                  <div style={{ fontSize: 11, color: DIM, marginTop: 6 }}>
                    Current: {latestDraftWords.toLocaleString()} / {manuscriptGoalTarget.toLocaleString()} words
                    {latestDraft?.sourceDraftKey && totalWordsInDraft(activeManuscript.drafts[latestDraft.sourceDraftKey]) > (parseInt(goalsForm.manuscriptTarget) || 0) &&
                      <span style={{ color: MUTED }}> — target raised to match previous draft</span>}
                  </div>
                )}
              </div>

              {/* Daily target */}
              <div style={{ marginBottom: 24 }}>
                <label style={{ fontSize: 12, color: SUBTEXT, display: "block", marginBottom: 6 }}>Daily writing goal (words)</label>
                <input type="number" min="0" placeholder="e.g. 500"
                  value={goalsForm.dailyTarget}
                  onChange={(e) => setGoalsForm((f) => ({ ...f, dailyTarget: e.target.value }))}
                  style={S.input} />
                <div style={{ fontSize: 11, color: DIM, marginTop: 6 }}>Only counts new words written — deletions don't reduce your progress.</div>
              </div>
            </>)}

            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setShowGoalsModal(false)}>Cancel</button>
              <button style={S.btnPrimary} onClick={saveGoals}>Save goals</button>
            </div>
          </div>
        </div>
      )}

      {showDeleteDraftModal && (() => {
        const order = activeManuscript?.draftOrder || [];
        const draftToDelete = activeManuscript?.drafts[order[order.length - 1]];
        return (
          <div style={S.overlay} onClick={() => setShowDeleteDraftModal(false)}>
            <div style={S.modal} onClick={(e) => e.stopPropagation()}>
              <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 8, fontWeight: 600 }}>Delete {draftToDelete?.label}?</div>
              <div style={{ fontSize: 13, color: MUTED, marginBottom: 24, lineHeight: 1.6 }}>
                This will permanently delete <span style={{ color: SUBTEXT }}>{draftToDelete?.label}</span> and all its content. This cannot be undone.
              </div>
              <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
                <button style={S.btnGhost} onClick={() => setShowDeleteDraftModal(false)}>Cancel</button>
                <button style={{ ...S.btnPrimary, background: "#7a3030" }} onClick={deleteLatestDraft}>Delete draft</button>
              </div>
            </div>
          </div>
        );
      })()}

      {showNewDraftModal && (
        <div style={S.overlay} onClick={() => setShowNewDraftModal(false)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            {(() => {
              const nextNum = (activeManuscript?.draftOrder?.length || 1) + 1;
              const sourceDraft = activeManuscript?.drafts[activeManuscript?.activeDraft];
              return (<>
                <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 4, fontWeight: 600 }}>Start Draft {nextNum}</div>
                <div style={{ fontSize: 13, color: MUTED, marginBottom: 20, lineHeight: 1.6 }}>Based on <span style={{ color: SUBTEXT }}>{sourceDraft?.label}</span>. How do you want to approach it?</div>
                <div style={{ display: "flex", gap: 10, marginBottom: 20 }}>
                  <div style={draftTypeCard("rewrite")} onClick={() => setNewDraftType("rewrite")}>
                    <div style={{ fontSize: 24, marginBottom: 8 }}>🔄</div>
                    <div style={{ fontSize: 13, color: "#d4cdc4", fontWeight: 600, marginBottom: 4 }}>Rewrite</div>
                    <div style={{ fontSize: 11, color: MUTED, lineHeight: 1.5 }}>See a summary of each scene from {sourceDraft?.label}, then rewrite from scratch.</div>
                  </div>
                  <div style={draftTypeCard("edit")} onClick={() => setNewDraftType("edit")}>
                    <div style={{ fontSize: 24, marginBottom: 8 }}>✏️</div>
                    <div style={{ fontSize: 13, color: "#d4cdc4", fontWeight: 600, marginBottom: 4 }}>Edit</div>
                    <div style={{ fontSize: 11, color: MUTED, lineHeight: 1.5 }}>Work on {sourceDraft?.label}'s text with AI suggestions for spelling, grammar, and flow.</div>
                  </div>
                </div>
                <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
                  <button style={S.btnGhost} onClick={() => setShowNewDraftModal(false)}>Cancel</button>
                  <button style={S.btnPrimary} onClick={createNextDraft}>Create Draft {nextNum}</button>
                </div>
              </>);
            })()}
          </div>
        </div>
      )}
      {/* ── API KEY MODAL (Electron) ── */}
      {showApiKeyModal && (
        <div style={S.overlay} onClick={() => setShowApiKeyModal(false)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 8, fontWeight: 600 }}>Anthropic API Key</div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 16, lineHeight: 1.7 }}>
              Your key is stored locally at <span style={{ color: SUBTEXT, fontFamily: "monospace", fontSize: 12 }}>~/Documents/Scribe/api-key.txt</span> and never leaves your computer except to call Anthropic's API.
            </div>
            <div style={{ marginBottom: 8 }}>
              <a href="https://console.anthropic.com/settings/keys" style={{ fontSize: 12, color: ACCENT, textDecoration: "underline" }}
                onClick={(e) => { e.preventDefault(); if (IS_ELECTRON) require("electron").shell?.openExternal("https://console.anthropic.com/settings/keys"); }}>
                Get a key at console.anthropic.com →
              </a>
            </div>
            <label style={{ fontSize: 13, color: "#6a6560" }}>API Key</label>
            <input
              style={{ ...S.input, fontFamily: "monospace", letterSpacing: "0.05em" }}
              type="password"
              value={apiKeyInput}
              onChange={(e) => setApiKeyInput(e.target.value)}
              placeholder="sk-ant-api03-…"
              autoFocus
              onKeyDown={(e) => e.key === "Enter" && handleSaveApiKey()}
            />
            <div style={{ display: "flex", gap: 8, marginTop: 20, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setShowApiKeyModal(false)}>Cancel</button>
              {apiKey && (
                <button style={{ ...S.btnGhost, color: "#7a5050", borderColor: "#4a2a2a" }}
                  onClick={async () => { await window.scribe.saveApiKey(""); setApiKey(""); setShowApiKeyModal(false); }}>
                  Remove key
                </button>
              )}
              <button style={S.btnPrimary} onClick={handleSaveApiKey} disabled={apiKeySaving}>
                {apiKeySaving ? "Saving…" : "Save key"}
              </button>
            </div>
          </div>
        </div>
      )}
      {/* ── RESTORE FROM BACKUP MODAL (Electron) ── */}
      {showBackupsModal && (
        <div style={S.overlay} onClick={() => !restoringBackup && setShowBackupsModal(false)}>
          <div style={{ ...S.modal, maxWidth: 520, width: "90%" }} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 8, fontWeight: 600 }}>Restore from backup</div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 16, lineHeight: 1.6 }}>
              Scribe saves an automatic backup of all your manuscripts once a day. Pick a date to roll back to.
              Your current data is preserved as <span style={{ color: SUBTEXT, fontFamily: "monospace", fontSize: 12 }}>manuscripts-before-restore.json</span> before any restore.
            </div>
            {backupLoading ? (
              <div style={{ fontSize: 13, color: DIM, padding: "24px 0", textAlign: "center" }}>Loading backups…</div>
            ) : backupList.length === 0 ? (
              <div style={{ fontSize: 13, color: DIM, padding: "24px 0", textAlign: "center" }}>No backups found yet. They'll appear here after your first save on a new day.</div>
            ) : (
              <div style={{ maxHeight: 320, overflowY: "auto", display: "flex", flexDirection: "column", gap: 6, marginBottom: 4 }}>
                {backupList.map((b) => (
                  <div key={b.fileName} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, padding: "10px 12px", background: CB, border: `1px solid ${BORDER}`, borderRadius: 6 }}>
                    <div style={{ minWidth: 0 }}>
                      <div style={{ fontSize: 13, color: "#d4cdc4", fontWeight: 600 }}>{b.day}</div>
                      <div style={{ fontSize: 11, color: DIM, marginTop: 2 }}>
                        {b.manuscripts != null ? `${b.manuscripts} manuscript${b.manuscripts === 1 ? "" : "s"}` : "—"}
                        {b.sizeBytes != null ? ` · ${(b.sizeBytes / 1024).toFixed(0)} KB` : ""}
                      </div>
                    </div>
                    <button
                      style={{ ...S.btnGhost, flexShrink: 0, opacity: restoringBackup ? 0.5 : 1 }}
                      disabled={!!restoringBackup}
                      onClick={() => restoreFromBackup(b.fileName)}>
                      {restoringBackup === b.fileName ? "Restoring…" : "Restore"}
                    </button>
                  </div>
                ))}
              </div>
            )}
            <div style={{ display: "flex", gap: 8, marginTop: 20, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} disabled={!!restoringBackup} onClick={() => setShowBackupsModal(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* Scene version history */}
      {showHistory && activeScene && (
        <div style={S.overlay} onClick={() => setShowHistory(false)}>
          <div style={{ ...S.modal, maxWidth: 560, width: "92%" }} onClick={(e) => e.stopPropagation()}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6 }}>
              <div style={{ fontSize: 16, color: "#d4cdc4", fontWeight: 600 }}>Version history</div>
              <button style={S.btnGhost} onClick={() => takeSceneSnapshot(activeSceneId, { label: "manual" })}>+ Snapshot now</button>
            </div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 16, lineHeight: 1.6 }}>
              Saved versions of <span style={{ color: SUBTEXT }}>{activeScene.title || "this scene"}</span>. Scribe also captures one automatically when you switch scenes. Restoring keeps your current text as a new version first.
            </div>
            {(() => {
              const snaps = [...(activeScene.snapshots || [])].reverse(); // newest first
              if (snaps.length === 0) return (
                <div style={{ fontSize: 13, color: DIM, padding: "24px 0", textAlign: "center" }}>No versions yet. Click "Snapshot now" to save one, or keep writing — Scribe snapshots automatically as you move between scenes.</div>
              );
              return (
                <div style={{ maxHeight: 360, overflowY: "auto", display: "flex", flexDirection: "column", gap: 6 }}>
                  {snaps.map((s) => {
                    const preview = htmlToText(s.content || "").slice(0, 160);
                    return (
                      <div key={s.id} style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: 12, padding: "10px 12px", background: CB, border: `1px solid ${BORDER}`, borderRadius: 6 }}>
                        <div style={{ minWidth: 0, flex: 1 }}>
                          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                            <span style={{ fontSize: 13, color: "#d4cdc4", fontWeight: 600 }}>{relativeTime(s.createdAt)}</span>
                            <span style={{ fontSize: 11, color: DIM }}>{(s.wordCount || 0).toLocaleString()} words</span>
                            {s.label === "before restore" ? (
                              <span style={{ fontSize: 10, color: "#bf9a6a", border: `1px solid ${BORDER}`, borderRadius: 3, padding: "1px 5px" }}>pre-restore</span>
                            ) : s.auto ? (
                              <span style={{ fontSize: 10, color: DIM, border: `1px solid ${BORDER}`, borderRadius: 3, padding: "1px 5px" }}>auto</span>
                            ) : (
                              <span style={{ fontSize: 10, color: ACCENT, border: `1px solid ${BORDER}`, borderRadius: 3, padding: "1px 5px" }}>manual</span>
                            )}
                          </div>
                          <div style={{ fontSize: 12, color: MUTED, marginTop: 4, lineHeight: 1.5, overflow: "hidden", display: "-webkit-box", WebkitLineClamp: 2, WebkitBoxOrient: "vertical" }}>
                            {preview || <span style={{ fontStyle: "italic", color: DIM }}>(empty)</span>}
                          </div>
                        </div>
                        <div style={{ display: "flex", flexDirection: "column", gap: 4, flexShrink: 0 }}>
                          <button style={S.btnGhost} onClick={() => { restoreSceneSnapshot(activeSceneId, s.id); setShowHistory(false); }}>Restore</button>
                          <button style={{ ...S.btnGhost, color: "#bf6a6a", fontSize: 11 }} onClick={() => deleteSceneSnapshot(activeSceneId, s.id)}>Delete</button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              );
            })()}
            <div style={{ display: "flex", gap: 8, marginTop: 20, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setShowHistory(false)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {deletingNote && (
        <div style={S.overlay} onClick={() => setDeletingNote(null)}>
          <div style={S.modal} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: 16, color: "#d4cdc4", marginBottom: 8, fontWeight: 600 }}>Delete “{deletingNote.title}”?</div>
            <div style={{ fontSize: 13, color: MUTED, marginBottom: 24, lineHeight: 1.6 }}>
              This permanently deletes the note. This cannot be undone.
            </div>
            <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
              <button style={S.btnGhost} onClick={() => setDeletingNote(null)}>Cancel</button>
              <button style={{ ...S.btnPrimary, background: "#7a3030" }} onClick={() => deleteNoteFile(deletingNote.section, deletingNote.fileId)}>Delete note</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
