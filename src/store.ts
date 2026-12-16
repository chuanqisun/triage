import { get, set } from "idb-keyval";
import { clearTokens, getStoredTokens, handleOAuthCallback, startSignIn } from "./auth.ts";
import {
  fetchOpenTasks,
  fetchTodoLists,
  patchChecklistItem,
  patchTaskStatus,
  proposeLabels,
  scoreTasksAcrossLabels,
  type ChecklistItem,
  type ProposedLabel,
  type TodoList,
  type TodoTask,
} from "./api.ts";

const GEMINI_KEY_STORAGE = "gemini_api_key";
const IDB_SELECTED_LIST = "triage:selectedListId";
const idbListKey = (id: string) => `triage:list:${id}`;

interface PersistedWorkspace {
  tasks: TodoTask[];
  labels: ProposedLabel[];
  scoresByTaskId: Record<string, number[]>;
  cutoff: number;
  selectedTab: string;
}

export type AppEvent =
  | "categorize:item"
  | "categorize:done"
  | "sort:item"
  | "sort:done"
  | "item:done"
  | "item:open";

export interface TabData {
  key: string;
  title: string;
  description: string;
  items: Array<{ task: TodoTask; score?: string }>;
}

const mergeTasks = (cached: TodoTask[], fresh: TodoTask[]): TodoTask[] => {
  const freshById = new Map(fresh.map((t) => [t.id, t]));
  const seen = new Set<string>();
  const kept: TodoTask[] = [];
  for (const old of cached) {
    const updated = freshById.get(old.id);
    if (updated || old.status === "completed") {
      kept.push(updated ?? old);
      seen.add(old.id);
    }
  }
  return [...fresh.filter((t) => !seen.has(t.id)), ...kept];
};

const readGeminiKey = () => {
  try {
    return localStorage.getItem(GEMINI_KEY_STORAGE) ?? "";
  } catch {
    return "";
  }
};

export const state = {
  signedIn: Boolean(getStoredTokens()?.accessToken),
  lists: [] as TodoList[],
  selectedListIdx: 0,
  loadedListId: null as string | null,
  tasks: [] as TodoTask[],
  labels: [] as ProposedLabel[],
  scoresByTaskId: {} as Record<string, number[]>,
  cutoff: 0.5,
  selectedTab: "all",
  geminiKey: readGeminiKey(),
  busy: false,
  togglingIds: new Set<string>(),
  logs: [] as string[],
  progress: null as string | null,
};

let abort: AbortController | null = null;
let persistTimer: number | null = null;
let onChange: () => void = () => {};
const eventListeners = new Set<(event: AppEvent) => void>();

export const subscribe = (listener: () => void) => {
  onChange = listener;
};

export const onEvent = (listener: (event: AppEvent) => void) => {
  eventListeners.add(listener);
  return () => eventListeners.delete(listener);
};

const emit = (event: AppEvent) => {
  for (const listener of eventListeners) listener(event);
};

export const currentList = () => state.lists[state.selectedListIdx] ?? null;

function persistNow() {
  if (persistTimer !== null) {
    window.clearTimeout(persistTimer);
    persistTimer = null;
  }
  const list = currentList();
  if (!list || state.loadedListId !== list.id) return;
  const snapshot: PersistedWorkspace = {
    tasks: state.tasks,
    labels: state.labels,
    scoresByTaskId: state.scoresByTaskId,
    cutoff: state.cutoff,
    selectedTab: state.selectedTab,
  };
  void set(idbListKey(list.id), snapshot).catch(() => {});
}

function commit(persist?: "now" | "debounced") {
  if (persist === "now") {
    persistNow();
  } else if (persist === "debounced") {
    if (persistTimer !== null) window.clearTimeout(persistTimer);
    persistTimer = window.setTimeout(persistNow, 150);
  }
  onChange();
}

function log(msg: string) {
  const ts = new Date().toLocaleTimeString([], { hour12: false });
  state.progress = null;
  state.logs.push(`[${ts}] ${msg}`);
  commit();
}

const logError = (ctx: string, err: unknown) =>
  log(`ERROR (${ctx}): ${err instanceof Error ? err.message : String(err)}`);

function resetWorkspace() {
  state.loadedListId = null;
  state.tasks = [];
  state.labels = [];
  state.scoresByTaskId = {};
  state.cutoff = 0.5;
  state.selectedTab = "all";
  state.progress = null;
}

export function getTabs(): TabData[] {
  const { labels, tasks, scoresByTaskId, cutoff, busy } = state;
  const tabs: TabData[] = [];

  if (labels.length > 0) {
    const scored = tasks.some((t) => scoresByTaskId[t.id]?.length === labels.length);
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
        .filter((t) => !matched.has(t.id) && (!busy || scoresByTaskId[t.id]?.length === labels.length))
        .map((task) => {
          const s = scoresByTaskId[task.id];
          return { task, maxFit: s?.length === labels.length ? Math.max(...s) : -1 };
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
  return tabs;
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

async function runBusy(ctx: string, fn: (signal: AbortSignal) => Promise<void>) {
  state.busy = true;
  commit();
  try {
    await runAbortable(ctx, fn);
  } finally {
    state.busy = false;
    state.progress = null;
    commit("now");
  }
}

async function runToggle(
  lockKey: string,
  ctx: string,
  apply: () => () => void,
  sync: () => Promise<string>
) {
  if (state.togglingIds.has(lockKey)) return;
  const revert = apply();
  state.togglingIds.add(lockKey);
  commit();
  try {
    const msg = await sync();
    persistNow();
    log(msg);
  } catch (err) {
    revert();
    logError(ctx, err);
  } finally {
    state.togglingIds.delete(lockKey);
    commit();
  }
}

const loadListItems = (list: TodoList) =>
  runAbortable("fetch items", async (signal) => {
    if (persistTimer !== null) persistNow();
    if (state.loadedListId !== list.id) {
      resetWorkspace();
      const saved = await get<PersistedWorkspace>(idbListKey(list.id)).catch(() => undefined);
      if (signal.aborted) return;
      state.loadedListId = list.id;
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
    }

    log(`Fetch: syncing open items for "${list.displayName}"...`);
    const fresh = await fetchOpenTasks(list.id, signal);
    state.tasks = state.tasks.length ? mergeTasks(state.tasks, fresh) : fresh;
    commit("now");
    log(
      `Fetch: synced ${fresh.length} open item(s) from "${list.displayName}" (${state.tasks.length} total displayed).`
    );
  });

const loadLists = () =>
  runAbortable("fetch lists", async (signal) => {
    if (persistTimer !== null) persistNow();
    state.lists = [];
    state.selectedListIdx = 0;
    resetWorkspace();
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

export function selectList(idx: number) {
  state.selectedListIdx = idx;
  const chosen = currentList();
  if (chosen) {
    void set(IDB_SELECTED_LIST, chosen.id).catch(() => {});
    void loadListItems(chosen);
  }
}

export function reload() {
  const list = currentList();
  void (list ? loadListItems(list) : loadLists());
}

export function categorize() {
  const key = state.geminiKey.trim();
  if (!key || !currentList() || !state.tasks.length || state.busy) return;
  const prevLabels = state.labels;
  const prevScores = state.scoresByTaskId;
  const prevTab = state.selectedTab;

  state.labels = [];
  state.scoresByTaskId = {};
  state.selectedTab = "all";

  void runBusy("categorize", async (signal) => {
    log(`Categorize: streaming categories with gemini-4-hydrogen for ${state.tasks.length} tasks...`);
    try {
      await proposeLabels(state.tasks, key, signal, (label) => {
        state.labels = [...state.labels, label];
        state.progress = `Categorizing: ${state.labels.length} category(ies) proposed...`;
        emit("categorize:item");
        commit();
      });
      emit("categorize:done");
      log(
        `Categorize: proposed ${state.labels.length} categories (${state.labels.map((l) => l.name).join(", ")}). Click Sort to score items.`
      );
    } catch (err) {
      if (state.labels.length === 0) {
        state.labels = prevLabels;
        state.scoresByTaskId = prevScores;
        state.selectedTab = prevTab;
      }
      throw err;
    }
  });
}

export function sort() {
  const key = state.geminiKey.trim();
  if (!key || !currentList() || !state.tasks.length || !state.labels.length || state.busy) return;
  state.scoresByTaskId = {};
  if (state.selectedTab === "all") state.selectedTab = "label_0";
  void runBusy("sort", async (signal) => {
    log(
      `Sort: scoring ${state.tasks.length} tasks across ${state.labels.length} categories with gemini-decision-2...`
    );
    await scoreTasksAcrossLabels(state.tasks, state.labels, key, signal, (id, scores, d, tot) => {
      state.scoresByTaskId[id] = scores;
      state.progress = `Sorting ${d}/${tot} tasks with gemini-decision-2...`;
      emit("sort:item");
      commit();
    });
    emit("sort:done");
    log(`Sort: scored ${state.tasks.length} tasks across ${state.labels.length} categories.`);
  });
}

export function toggleTask(task: TodoTask) {
  const list = currentList();
  if (!list) return;
  const prevStatus = task.status;
  const prevModified = task.lastModifiedDateTime;
  const next = prevStatus === "completed" ? "notStarted" : "completed";
  void runToggle(
    task.id,
    "toggle task",
    () => {
      task.status = next;
      task.lastModifiedDateTime = new Date().toISOString();
      emit(next === "completed" ? "item:done" : "item:open");
      return () => {
        task.status = prevStatus;
        task.lastModifiedDateTime = prevModified;
      };
    },
    async () => {
      const updated = await patchTaskStatus(list.id, task.id, next);
      task.status = updated.status ?? next;
      if (updated.lastModifiedDateTime) task.lastModifiedDateTime = updated.lastModifiedDateTime;
      return `Marked ${next === "completed" ? "done" : "open"}: "${task.title || "(untitled)"}"`;
    }
  );
}

export function toggleStep(task: TodoTask, item: ChecklistItem) {
  const list = currentList();
  if (!list) return;
  const prevChecked = item.isChecked;
  const next = !prevChecked;
  void runToggle(
    `${task.id}:${item.id}`,
    "toggle step",
    () => {
      item.isChecked = next;
      emit(next ? "item:done" : "item:open");
      return () => {
        item.isChecked = prevChecked;
      };
    },
    async () => {
      const updated = await patchChecklistItem(list.id, task.id, item.id, next);
      item.isChecked = updated.isChecked ?? next;
      return `Marked step ${item.isChecked ? "done" : "open"}: "${item.displayName}"`;
    }
  );
}

export function setGeminiKey(value: string) {
  state.geminiKey = value;
  try {
    const trimmed = value.trim();
    if (trimmed) localStorage.setItem(GEMINI_KEY_STORAGE, trimmed);
    else localStorage.removeItem(GEMINI_KEY_STORAGE);
  } catch {
    // Ignore storage errors
  }
  commit();
}

export function setCutoff(value: number) {
  state.cutoff = value;
  commit("debounced");
}

export function setTab(key: string) {
  state.selectedTab = key;
  commit("now");
}

export function toggleAuth() {
  if (!state.signedIn) {
    log("Auth: redirecting to Microsoft sign-in...");
    void startSignIn();
    return;
  }
  if (persistTimer !== null) persistNow();
  abort?.abort();
  clearTokens();
  state.signedIn = false;
  state.lists = [];
  state.selectedListIdx = 0;
  resetWorkspace();
  log("Auth: signed out.");
}

export function init() {
  commit();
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
        void loadLists();
      } else {
        log("Auth: not signed in.");
      }
    })
    .catch((err) => logError("auth", err));
}
