import "./style.css";
import { html, nothing, render } from "lit-html";
import type { TodoTask } from "./api.ts";
import { playSfx, unlockSfx, type SoundCue } from "./sfx.ts";
import {
  categorize,
  currentList,
  getTabs,
  init,
  onEvent,
  reload,
  selectList,
  setCutoff,
  setGeminiKey,
  setTab,
  sort,
  state,
  subscribe,
  toggleAuth,
  toggleStep,
  toggleTask,
  type AppEvent,
} from "./store.ts";

const URL_RE = /https?:\/\/[^\s<>"'`]+/gi;
const TIME_UNITS: ReadonlyArray<[number, string]> = [
  [31_536_000, "y"],
  [2_592_000, "mo"],
  [86_400, "d"],
  [3_600, "h"],
  [60, "m"],
];

function relativeTime(iso?: string): string {
  if (!iso) return "";
  const sec = Math.max(0, Math.floor((Date.now() - new Date(iso).getTime()) / 1000));
  if (Number.isNaN(sec)) return "";
  for (const [unit, suffix] of TIME_UNITS) {
    if (sec >= unit) return `${Math.floor(sec / unit)}${suffix}`;
  }
  return "now";
}

function linkify(text: string) {
  const out: Array<string | ReturnType<typeof html>> = [];
  let last = 0;
  for (const match of text.matchAll(URL_RE)) {
    const start = match.index!;
    let url = match[0];
    while (/[.,;:!?]$/.test(url)) url = url.slice(0, -1);
    while (url.endsWith(")") && (url.match(/\(/g)?.length ?? 0) < (url.match(/\)/g)?.length ?? 0)) {
      url = url.slice(0, -1);
    }
    if (start > last) out.push(text.slice(last, start));
    out.push(html`<a href=${url} target="_blank" rel="noopener noreferrer">${url}</a>`);
    last = start + url.length;
  }
  if (last < text.length) out.push(text.slice(last));
  return out.length ? out : text;
}

const taskTemplate = ({ task, score }: { task: TodoTask; score?: string }) => {
  const done = task.status === "completed";
  const notes = task.body?.content?.trim();
  const timeText = relativeTime(task.lastModifiedDateTime);
  const updatedTitle = task.lastModifiedDateTime
    ? `Last updated: ${new Date(task.lastModifiedDateTime).toLocaleString()}`
    : "";

  return html`<li class=${done ? "task-item is-done" : "task-item"}>
<div class="task-header">
<button type="button" class="done-circle" aria-pressed=${String(done)} title=${done ? "Mark as open" : "Mark as done"} ?disabled=${state.togglingIds.has(task.id)} @click=${() => toggleTask(task)}></button>
<span class="task-title">${linkify(task.title || "(untitled)")}</span>
${timeText || score ? html`<span class="task-meta">${timeText ? html`<span class="task-time" title=${updatedTitle}>${timeText}</span>` : nothing}${timeText && score ? html`<span class="task-sep">·</span>` : nothing}${score ? html`<span class="task-score">${score}</span>` : nothing}</span>` : nothing}
</div>
${task.checklistItems?.length ? html`<ul class="task-checklist">${task.checklistItems.map((c) => html`<li class=${c.isChecked ? "step-item is-done" : "step-item"}><button type="button" class="done-circle small" aria-pressed=${String(c.isChecked)} title=${c.isChecked ? "Mark step open" : "Mark step done"} ?disabled=${state.togglingIds.has(`${task.id}:${c.id}`)} @click=${() => toggleStep(task, c)}></button><span class="step-title">${linkify(c.displayName)}</span></li>`)}</ul>` : nothing}
${notes ? html`<pre class="task-notes">${linkify(notes)}</pre>` : nothing}
</li>`;
};

const appTemplate = () => {
  const list = currentList();
  const tabs = list ? getTabs() : [];
  const activeTab = tabs.find((t) => t.key === state.selectedTab) ?? tabs.at(-1);
  const canCategorize = state.signedIn && !state.busy && state.tasks.length > 0 && Boolean(state.geminiKey.trim());
  const canSort = canCategorize && state.labels.length > 0;

  return html`<header class="app-header">
<div class="header-left">
<select aria-label="To Do List" ?disabled=${!state.signedIn || !state.lists.length} .value=${String(state.selectedListIdx)} @change=${(e: Event) => selectList(Number((e.target as HTMLSelectElement).value))}>${state.lists.map((l, i) => html`<option value=${String(i)} ?selected=${i === state.selectedListIdx}>${l.displayName}</option>`)}</select>
<input name="gemini-api-key-no-autofill" type="password" size="28" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" data-1p-ignore="true" data-lpignore="true" data-bwignore="true" data-form-type="other" placeholder="Gemini API key" aria-label="Gemini API key" .value=${state.geminiKey} @input=${(e: Event) => setGeminiKey((e.target as HTMLInputElement).value)} />
<button type="button" ?disabled=${!canCategorize} @click=${categorize}>Categorize</button>
<button type="button" ?disabled=${!canSort} @click=${sort}>Sort</button>
<label class="header-slider">Cutoff <input type="range" min="0" max="1" step="0.01" .value=${String(state.cutoff)} @input=${(e: Event) => setCutoff(Number((e.target as HTMLInputElement).value))} /> <span>${state.cutoff.toFixed(2)}</span></label>
</div>
<div class="header-right">
<button type="button" ?disabled=${!state.signedIn} @click=${reload}>Reload</button>
<button type="button" @click=${toggleAuth}>${state.signedIn ? "Sign out" : "Sign in"}</button>
</div>
</header>
<main class="app-main">
${list && activeTab ? html`<div class="group-controls">
<div class="tab-bar" role="tablist">${tabs.map((t) => html`<button type="button" role="tab" title=${t.description} aria-selected=${String(t.key === activeTab.key)} @click=${() => setTab(t.key)}>${t.title}</button>`)}</div>
</div>
<div role="tabpanel">${activeTab.items.length ? html`<ol class="task-list">${activeTab.items.map((item) => taskTemplate(item))}</ol>` : html`<p>(No items.)</p>`}</div>` : nothing}
</main>
<footer class="app-footer">
<details class="log-drawer" @toggle=${(e: Event) => {
    const d = e.target as HTMLDetailsElement;
    const pre = d.querySelector<HTMLPreElement>(".log-list");
    if (d.open && pre) pre.scrollTop = pre.scrollHeight;
  }}>
<summary>${state.progress ?? state.logs.at(-1) ?? "Idle."}</summary>
<pre class="log-list">${state.logs.join("\n")}</pre>
</details>
</footer>`;
};

const root = document.getElementById("app")!;
let rafId: number | null = null;

function paint() {
  rafId = null;
  render(appTemplate(), root);
  const drawer = root.querySelector<HTMLDetailsElement>(".log-drawer");
  const pre = root.querySelector<HTMLPreElement>(".log-list");
  if (drawer?.open && pre) pre.scrollTop = pre.scrollHeight;
}

const EVENT_TO_SFX: Record<AppEvent, SoundCue> = {
  "categorize:item": "sortTick",
  "categorize:done": "sortComplete",
  "sort:item": "sortTick",
  "sort:done": "sortComplete",
  "item:done": "done",
  "item:open": "reopen",
};

const unlockOnce = () => {
  unlockSfx();
  window.removeEventListener("pointerdown", unlockOnce, true);
  window.removeEventListener("keydown", unlockOnce, true);
};
window.addEventListener("pointerdown", unlockOnce, true);
window.addEventListener("keydown", unlockOnce, true);

onEvent((ev) => playSfx(EVENT_TO_SFX[ev]));

subscribe(() => {
  if (rafId === null) rafId = requestAnimationFrame(paint);
});

paint();
init();
