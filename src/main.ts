import "./style.css";
import { html, nothing, render } from "lit-html";
import { get, set } from "idb-keyval";
import { clearTokens, getStoredTokens, handleOAuthCallback, startSignIn } from "./auth.ts";
import {
  fetchOpenTasks,
  fetchTodoLists,
  patchChecklistItem,
  patchTaskStatus,
  proposeLabels,
  scoreTasksAcrossLabels,
  type ProposedLabel,
  type TodoList,
  type TodoTask,
} from "./api.ts";

const GEMINI_KEY_STORAGE = "gemini_api_key";
const IDB_SELECTED_LIST = "triage:selectedListId";
const idbListKey = (listId: string) => `triage:list:${listId}`;
const URL_RE = /https?:\/\/[^\s<>"'`]+/gi;
const TIME_UNITS: ReadonlyArray<[number, string]> = [
  [31_536_000, "y"],
  [2_592_000, "mo"],
  [86_400, "d"],
  [3_600, "h"],
  [60, "m"],
];

interface PersistedListState {
  tasks: TodoTask[];
  labels: ProposedLabel[];
  scoresByTaskId: Record<string, number[]>;
  cutoff: number;
  selectedTab: string;
}

interface TabData {
  key: string;
  title: string;
  description: string;
  items: Array<{ task: TodoTask; score?: string }>;
}

const readStorage = (key: string) => {
  try {
    return localStorage.getItem(key) ?? "";
  } catch {
    return "";
  }
};

const root = document.getElementById("app")!;
let abort: AbortController | null = null;
let persistTimer: number | null = null;

const state = {
  signedIn: Boolean(getStoredTokens()?.accessToken),
  lists: [] as TodoList[],
  selectedListIdx: 0,
  tasks: [] as TodoTask[],
  geminiKey: readStorage(GEMINI_KEY_STORAGE),
  busy: false,
  labels: [] as ProposedLabel[],
  scoresByTaskId: {} as Record<string, number[]>,
  cutoff: 0.5,
  selectedTab: "all",
  togglingIds: new Set<string>(),
  logs: [] as string[],
  progress: null as string | null,
};

const currentList = () => state.lists[state.selectedListIdx] ?? null;
const hasScores = () =>
  state.labels.length > 0 &&
  state.tasks.some((t) => state.scoresByTaskId[t.id]?.length === state.labels.length);

// --- Persistence (idb-keyval) ---

function persistCurrentList() {
  const list = currentList();
  if (!list) return;
  const snapshot: PersistedListState = {
    tasks: state.tasks,
    labels: state.labels,
    scoresByTaskId: state.scoresByTaskId,
    cutoff: state.cutoff,
    selectedTab: state.selectedTab,
  };
  void set(idbListKey(list.id), snapshot).catch(() => {});
}

function schedulePersist() {
  if (persistTimer !== null) window.clearTimeout(persistTimer);
  persistTimer = window.setTimeout(() => {
    persistTimer = null;
    persistCurrentList();
  }, 150);
}

function mergeTasks(cached: TodoTask[], fresh: TodoTask[]): TodoTask[] {
  const freshById = new Map(fresh.map((t) => [t.id, t]));
  const seen = new Set<string>();
  const kept: TodoTask[] = [];

  for (const old of cached) {
    const updated = freshById.get(old.id);
    if (updated) {
      kept.push(updated);
      seen.add(old.id);
    } else if (old.status === "completed") {
      // Keep items marked done in Triage across reloads
      kept.push(old);
      seen.add(old.id);
    }
  }

  const added = fresh.filter((t) => !seen.has(t.id));
  return [...added, ...kept];
}

// --- Derived Tabs (memoized) ---

let tabsMemo: {
  key: [ProposedLabel[], Record<string, number[]>, number, TodoTask[], boolean];
  value: TabData[];
} | null = null;

function getTabs(): TabData[] {
  if (
    tabsMemo &&
    tabsMemo.key[0] === state.labels &&
    tabsMemo.key[1] === state.scoresByTaskId &&
    tabsMemo.key[2] === state.cutoff &&
    tabsMemo.key[3] === state.tasks &&
    tabsMemo.key[4] === state.busy
  ) {
    return tabsMemo.value;
  }

  const tabs: TabData[] = [];
  const { labels, tasks, scoresByTaskId, cutoff, busy } = state;

  if (labels.length > 0) {
    const scored = hasScores();
    const matched = new Set<string>();

    labels.forEach((lbl, li) => {
      const items = scored
        ? tasks
            .map((task) => ({ task, fit: scoresByTaskId[task.id]?.[li] }))
            .filter((e): e is { task: TodoTask; fit: number } => e.fit !== undefined && e.fit >= cutoff)
            .sort((a, b) => b.fit - a.fit)
        : [];
      items.forEach((e) => matched.add(e.task.id));
      tabs.push({
        key: `label_${li}`,
        title: `${lbl.name} (${items.length})`,
        description: lbl.description,
        items: items.map((e) => ({ task: e.task, score: e.fit.toFixed(2) })),
      });
    });

    if (scored) {
      const uncat = tasks
        .filter((t) => {
          if (matched.has(t.id)) return false;
          // While sorting is streaming, only show tasks already scored below cutoff
          if (busy) return scoresByTaskId[t.id]?.length === labels.length;
          return true;
        })
        .map((task) => {
          const s = scoresByTaskId[task.id];
          const maxFit = s?.length === labels.length ? Math.max(...s) : -1;
          return { task, maxFit };
        })
        .sort((a, b) => b.maxFit - a.maxFit);

      tabs.push({
        key: "uncategorized",
        title: `Uncategorized (${uncat.length})`,
        description: "Items whose highest fit across all labels is below the cutoff (or unscored).",
        items: uncat.map((e) => ({
          task: e.task,
          score: e.maxFit >= 0 ? `max ${e.maxFit.toFixed(2)}` : "unscored",
        })),
      });
    }
  }

  tabs.push({
    key: "all",
    title: `All (${tasks.length})`,
    description: "All items in this list (ungrouped).",
    items: tasks.map((task) => ({ task })),
  });

  tabsMemo = { key: [labels, scoresByTaskId, cutoff, tasks, busy], value: tabs };
  return tabs;
}

// --- Formatting & Render ---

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

function paint() {
  render(appTemplate(), root);
  const drawer = root.querySelector<HTMLDetailsElement>(".log-drawer");
  const pre = root.querySelector<HTMLPreElement>(".log-list");
  if (drawer?.open && pre) pre.scrollTop = pre.scrollHeight;
}

function log(msg: string) {
  const ts = new Date().toLocaleTimeString([], { hour12: false });
  state.progress = null;
  state.logs.push(`[${ts}] ${msg}`);
  paint();
}

const logError = (ctx: string, err: unknown) =>
  log(`ERROR (${ctx}): ${err instanceof Error ? err.message : String(err)}`);

function resetListView() {
  state.tasks = [];
  state.labels = [];
  state.scoresByTaskId = {};
  state.cutoff = 0.5;
  state.selectedTab = "all";
  state.progress = null;
}

async function runAbortable(ctx: string, fn: (signal: AbortSignal) => Promise<void>) {
  abort?.abort();
  abort = new AbortController();
  try {
    await fn(abort.signal);
  } catch (err) {
    if ((err as Error).name !== "AbortError") logError(ctx, err);
  }
}

// --- Actions ---

const loadListItems = (list: TodoList) =>
  runAbortable("fetch items", async (signal) => {
    resetListView();

    // 1. Hydrate preserved state from IndexedDB immediately
    const saved = await get<PersistedListState>(idbListKey(list.id)).catch(() => undefined);
    if (signal.aborted) return;

    if (saved) {
      state.tasks = saved.tasks ?? [];
      state.labels = saved.labels ?? [];
      state.scoresByTaskId = saved.scoresByTaskId ?? {};
      state.cutoff = typeof saved.cutoff === "number" ? saved.cutoff : 0.5;
      state.selectedTab = saved.selectedTab || "all";
      const doneCount = state.tasks.filter((t) => t.status === "completed").length;
      log(
        `Cache: restored ${state.tasks.length} item(s) (${doneCount} done), ${state.labels.length} category(ies) for "${list.displayName}".`
      );
    }

    // 2. Sync fresh open items from Graph and merge without losing categories, scores, or done items
    log(`Fetch: syncing open items for "${list.displayName}"...`);
    const fresh = await fetchOpenTasks(list.id, signal);
    state.tasks = saved ? mergeTasks(saved.tasks ?? [], fresh) : fresh;
    persistCurrentList();
    log(
      `Fetch: synced ${fresh.length} open item(s) from "${list.displayName}" (${state.tasks.length} total displayed).`
    );
  });

const loadLists = () =>
  runAbortable("fetch lists", async (signal) => {
    state.lists = [];
    state.selectedListIdx = 0;
    resetListView();
    log("Fetch: loading To Do lists...");

    const [lists, savedListId] = await Promise.all([
      fetchTodoLists(signal),
      get<string>(IDB_SELECTED_LIST).catch(() => undefined),
    ]);
    state.lists = lists;

    let idx = savedListId ? lists.findIndex((l) => l.id === savedListId) : -1;
    if (idx < 0) idx = Math.max(0, lists.findIndex((l) => l.wellknownListName === "defaultList"));
    state.selectedListIdx = idx;
    log(`Fetch: found ${lists.length} list(s).`);

    if (lists[idx]) await loadListItems(lists[idx]);
  });

async function runCategorize() {
  const key = state.geminiKey.trim();
  const list = currentList();
  if (!key || !list || !state.tasks.length) return;

  state.busy = true;
  paint();
  try {
    await runAbortable("categorize", async (signal) => {
      log(`Categorize: proposing categories with gemini-4-hydrogen for ${state.tasks.length} tasks...`);
      const labels = await proposeLabels(state.tasks, key, signal);
      state.labels = labels;
      state.scoresByTaskId = {};
      state.selectedTab = "all";
      persistCurrentList();
      log(
        `Categorize: proposed ${labels.length} categories (${labels.map((l) => l.name).join(", ")}). Click Sort to score items.`
      );
    });
  } finally {
    state.busy = false;
    state.progress = null;
    paint();
  }
}

async function runSort() {
  const key = state.geminiKey.trim();
  const list = currentList();
  if (!key || !list || !state.tasks.length || !state.labels.length) return;

  state.busy = true;
  state.scoresByTaskId = {};
  if (state.selectedTab === "all") state.selectedTab = "label_0";
  paint();
  try {
    await runAbortable("sort", async (signal) => {
      log(`Sort: scoring ${state.tasks.length} tasks across ${state.labels.length} categories with gemini-decision-2...`);
      await scoreTasksAcrossLabels(
        state.tasks,
        state.labels,
        key,
        signal,
        (taskId, scores, d, tot) => {
          state.scoresByTaskId = { ...state.scoresByTaskId, [taskId]: scores };
          state.progress = `Sorting ${d}/${tot} tasks with gemini-decision-2...`;
          paint();
        }
      );
      log(`Sort: scored ${state.tasks.length} tasks across ${state.labels.length} categories.`);
    });
  } finally {
    state.busy = false;
    state.progress = null;
    persistCurrentList();
    paint();
  }
}

async function toggleTask(task: TodoTask) {
  const list = currentList();
  if (!list || state.togglingIds.has(task.id)) return;

  const next = task.status === "completed" ? "notStarted" : "completed";
  state.togglingIds.add(task.id);
  paint();
  try {
    const updated = await patchTaskStatus(list.id, task.id, next);
    task.status = updated.status ?? next;
    if (updated.lastModifiedDateTime) task.lastModifiedDateTime = updated.lastModifiedDateTime;
    persistCurrentList();
    log(`Marked ${next === "completed" ? "done" : "open"}: "${task.title || "(untitled)"}"`);
  } catch (err) {
    logError("toggle task", err);
  } finally {
    state.togglingIds.delete(task.id);
    paint();
  }
}

async function toggleChecklistItem(
  task: TodoTask,
  item: NonNullable<TodoTask["checklistItems"]>[number]
) {
  const list = currentList();
  const key = `${task.id}:${item.id}`;
  if (!list || state.togglingIds.has(key)) return;

  const next = !item.isChecked;
  state.togglingIds.add(key);
  paint();
  try {
    const updated = await patchChecklistItem(list.id, task.id, item.id, next);
    item.isChecked = updated.isChecked ?? next;
    persistCurrentList();
    log(`Marked step ${item.isChecked ? "done" : "open"}: "${item.displayName}"`);
  } catch (err) {
    logError("toggle step", err);
  } finally {
    state.togglingIds.delete(key);
    paint();
  }
}

function toggleAuth() {
  if (!state.signedIn) {
    log("Auth: redirecting to Microsoft sign-in...");
    startSignIn();
    return;
  }
  abort?.abort();
  clearTokens();
  state.signedIn = false;
  state.lists = [];
  state.selectedListIdx = 0;
  resetListView();
  log("Auth: signed out.");
}

// --- Templates ---

const taskTemplate = ({ task, score }: { task: TodoTask; score?: string }) => {
  const done = task.status === "completed";
  const notes = task.body?.content?.trim();
  const timeText = relativeTime(task.lastModifiedDateTime);
  const updatedTitle = task.lastModifiedDateTime
    ? `Last updated: ${new Date(task.lastModifiedDateTime).toLocaleString()}`
    : "";

  return html`<li class=${done ? "task-item is-done" : "task-item"}>
<div class="task-header">
<button type="button" class="done-circle" aria-pressed=${String(done)} title=${done ? "Mark as open" : "Mark as done"} ?disabled=${state.togglingIds.has(task.id)} @click=${() => toggleTask(task)}>${done ? "✓" : ""}</button>
<span class="task-title">${linkify(task.title || "(untitled)")}</span>
${timeText || score ? html`<span class="task-meta">${timeText ? html`<span class="task-time" title=${updatedTitle}>${timeText}</span>` : nothing}${timeText && score ? html`<span class="task-sep">·</span>` : nothing}${score ? html`<span class="task-score">${score}</span>` : nothing}</span>` : nothing}
</div>
${task.checklistItems?.length ? html`<ul class="task-checklist">${task.checklistItems.map((c) => html`<li class=${c.isChecked ? "step-item is-done" : "step-item"}><button type="button" class="done-circle small" aria-pressed=${String(c.isChecked)} title=${c.isChecked ? "Mark step open" : "Mark step done"} ?disabled=${state.togglingIds.has(`${task.id}:${c.id}`)} @click=${() => toggleChecklistItem(task, c)}>${c.isChecked ? "✓" : ""}</button><span class="step-title">${linkify(c.displayName)}</span></li>`)}</ul>` : nothing}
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
<select aria-label="To Do List" ?disabled=${!state.signedIn || !state.lists.length} .value=${String(state.selectedListIdx)} @change=${(e: Event) => {
    state.selectedListIdx = Number((e.target as HTMLSelectElement).value);
    const chosen = currentList();
    if (chosen) {
      void set(IDB_SELECTED_LIST, chosen.id).catch(() => {});
      loadListItems(chosen);
    }
  }}>${state.lists.map((l, i) => html`<option value=${String(i)} ?selected=${i === state.selectedListIdx}>${l.displayName}</option>`)}</select>
<input name="gemini-api-key-no-autofill" type="password" size="28" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" data-1p-ignore="true" data-lpignore="true" data-bwignore="true" data-form-type="other" placeholder="Gemini API key" aria-label="Gemini API key" .value=${state.geminiKey} @input=${(e: Event) => {
    state.geminiKey = (e.target as HTMLInputElement).value;
    try {
      const trimmed = state.geminiKey.trim();
      if (trimmed) localStorage.setItem(GEMINI_KEY_STORAGE, trimmed);
      else localStorage.removeItem(GEMINI_KEY_STORAGE);
    } catch {
      // Ignore storage errors
    }
    paint();
  }} />
<button type="button" ?disabled=${!canCategorize} @click=${runCategorize}>Categorize</button>
<button type="button" ?disabled=${!canSort} @click=${runSort}>Sort</button>
<label class="header-slider">Cutoff <input type="range" min="0" max="1" step="0.01" .value=${String(state.cutoff)} @input=${(e: Event) => {
    state.cutoff = Number((e.target as HTMLInputElement).value);
    paint();
    schedulePersist();
  }} /> <span>${state.cutoff.toFixed(2)}</span></label>
</div>
<div class="header-right">
<button type="button" ?disabled=${!state.signedIn} @click=${() => (list ? loadListItems(list) : loadLists())}>Reload</button>
<button type="button" @click=${toggleAuth}>${state.signedIn ? "Sign out" : "Sign in"}</button>
</div>
</header>
<main class="app-main">
${list && activeTab ? html`<div class="group-controls">
<div class="tab-bar" role="tablist">${tabs.map((t) => html`<button type="button" role="tab" title=${t.description} aria-selected=${String(t.key === activeTab.key)} @click=${() => {
    state.selectedTab = t.key;
    persistCurrentList();
    paint();
  }}>${t.title}</button>`)}</div>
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

// --- Bootstrap ---

paint();

handleOAuthCallback()
  .then((fresh) => {
    const tokens = fresh ?? getStoredTokens();
    state.signedIn = Boolean(tokens?.accessToken);
    if (tokens?.accessToken) {
      log(
        fresh
          ? `Auth: signed in (scopes: ${tokens.scope ?? "unknown"}).`
          : `Auth: restored session (expires ${new Date(tokens.expiresAt).toLocaleTimeString()}, scopes: ${tokens.scope ?? "unknown"}).`
      );
      loadLists();
    } else {
      log("Auth: not signed in.");
    }
  })
  .catch((err) => logError("auth", err));
