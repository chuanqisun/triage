import { clearTokens, getStoredTokens, handleOAuthCallback, startSignIn } from "./auth.ts";
import {
  fetchOpenTasks,
  fetchTodoLists,
  patchChecklistItem,
  patchTaskStatus,
  proposeLabels,
  scoreTasksAcrossLabels,
  type ChecklistItem,
  type TodoList,
  type TodoTask,
} from "./api.ts";
import {
  clearDoneTasks,
  deriveTabs,
  emptyWorkspace,
  getSelectedListId,
  loadWorkspace,
  mergeTasks,
  saveWorkspace,
  setSelectedListId,
  type Workspace,
} from "./workspace.ts";

const GEMINI_KEY_STORAGE = "gemini_api_key";

export type SoundCue = "sortTick" | "sortComplete" | "done" | "reopen" | "clean";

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
  ws: emptyWorkspace(),
  geminiKey: readGeminiKey(),
  busy: false,
  togglingIds: new Set<string>(),
  logs: [] as string[],
  progress: null as string | null,
};

let abort: AbortController | null = null;
let persistTimer: number | null = null;
let onChange: () => void = () => {};
let onCue: (cue: SoundCue) => void = () => {};

export const subscribe = (fn: () => void) => {
  onChange = fn;
};
export const setCueHandler = (fn: (cue: SoundCue) => void) => {
  onCue = fn;
};
export const currentList = () => state.lists[state.selectedListIdx] ?? null;
export const getTabs = () => deriveTabs(state.ws, state.busy);

function flushPersist() {
  if (persistTimer !== null) {
    window.clearTimeout(persistTimer);
    persistTimer = null;
  }
  const list = currentList();
  if (list && state.loadedListId === list.id) saveWorkspace(list.id, state.ws);
}

function commit(persist?: "now" | "debounced") {
  if (persist === "now") {
    flushPersist();
  } else if (persist === "debounced") {
    if (persistTimer !== null) window.clearTimeout(persistTimer);
    persistTimer = window.setTimeout(flushPersist, 150);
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

function clearSessionState() {
  state.lists = [];
  state.selectedListIdx = 0;
  state.loadedListId = null;
  state.ws = emptyWorkspace();
}

async function runAbortable(
  ctx: string,
  fn: (signal: AbortSignal) => Promise<void>,
  busy?: { listId: string; ws: Workspace }
) {
  abort?.abort();
  const ctrl = new AbortController();
  abort = ctrl;
  if (busy) {
    state.busy = true;
    commit();
  }
  try {
    await fn(ctrl.signal);
  } catch (err) {
    if (!ctrl.signal.aborted && (err as Error).name !== "AbortError") logError(ctx, err);
  } finally {
    if (busy && abort === ctrl) {
      state.busy = false;
      state.progress = null;
      if (state.ws === busy.ws && state.loadedListId === busy.listId) {
        saveWorkspace(busy.listId, busy.ws);
      }
      commit();
    }
  }
}

async function runToggle(
  lockKey: string,
  ctx: string,
  listId: string,
  ws: Workspace,
  apply: () => () => void,
  sync: () => Promise<string>
) {
  if (state.togglingIds.has(lockKey)) return;
  const revert = apply();
  state.togglingIds.add(lockKey);
  commit();
  try {
    const msg = await sync();
    saveWorkspace(listId, ws);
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
    if (persistTimer !== null) flushPersist();
    state.busy = false;
    state.progress = null;

    if (state.loadedListId !== list.id) {
      state.loadedListId = null;
      state.ws = emptyWorkspace();
      const saved = await loadWorkspace(list.id);
      if (signal.aborted) return;
      state.loadedListId = list.id;
      if (saved) {
        state.ws = saved;
        const doneCount = saved.tasks.filter((t) => t.status === "completed").length;
        log(
          `Cache: restored ${saved.tasks.length} item(s) (${doneCount} done), ${saved.labels.length} category(ies) for "${list.displayName}".`
        );
      }
    }

    const ws = state.ws;
    log(`Fetch: syncing open items for "${list.displayName}"...`);
    const fresh = await fetchOpenTasks(list.id, signal);
    if (signal.aborted || state.ws !== ws) return;
    ws.tasks = ws.tasks.length ? mergeTasks(ws.tasks, fresh) : fresh;
    saveWorkspace(list.id, ws);
    log(
      `Fetch: synced ${fresh.length} open item(s) from "${list.displayName}" (${ws.tasks.length} total displayed).`
    );
  });

const loadLists = () =>
  runAbortable("fetch lists", async (signal) => {
    if (persistTimer !== null) flushPersist();
    clearSessionState();
    log("Fetch: loading To Do lists...");

    const [lists, savedListId] = await Promise.all([fetchTodoLists(signal), getSelectedListId()]);
    if (signal.aborted) return;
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
    setSelectedListId(chosen.id);
    void loadListItems(chosen);
  }
}

export function reload() {
  const list = currentList();
  void (list ? loadListItems(list) : loadLists());
}

export function categorize() {
  const key = state.geminiKey.trim();
  const list = currentList();
  const ws = state.ws;
  if (!key || !list || !ws.tasks.length || state.busy) return;

  const prev = { labels: ws.labels, scores: ws.scoresByTaskId, tab: ws.selectedTab };
  ws.labels = [];
  ws.scoresByTaskId = {};
  ws.selectedTab = "all";

  void runAbortable(
    "categorize",
    async (signal) => {
      log(`Categorize: streaming categories with gemini-4-hydrogen for ${ws.tasks.length} tasks...`);
      try {
        await proposeLabels(ws.tasks, key, signal, (label) => {
          if (signal.aborted) return;
          ws.labels = [...ws.labels, label];
          state.progress = `Categorizing: ${ws.labels.length} category(ies) proposed...`;
          onCue("sortTick");
          commit();
        });
        if (signal.aborted) return;
        onCue("sortComplete");
        log(
          `Categorize: proposed ${ws.labels.length} categories (${ws.labels.map((l) => l.name).join(", ")}). Click Sort to score items.`
        );
      } catch (err) {
        if (!ws.labels.length) {
          ws.labels = prev.labels;
          ws.scoresByTaskId = prev.scores;
          ws.selectedTab = prev.tab;
          saveWorkspace(list.id, ws);
        }
        throw err;
      }
    },
    { listId: list.id, ws }
  );
}

export function sort() {
  const key = state.geminiKey.trim();
  const list = currentList();
  const ws = state.ws;
  if (!key || !list || !ws.tasks.length || !ws.labels.length || state.busy) return;

  ws.scoresByTaskId = {};
  if (ws.selectedTab === "all") ws.selectedTab = "label_0";

  void runAbortable(
    "sort",
    async (signal) => {
      log(
        `Sort: scoring ${ws.tasks.length} tasks across ${ws.labels.length} categories with gemini-decision-2...`
      );
      await scoreTasksAcrossLabels(ws.tasks, ws.labels, key, signal, (id, scores, d, tot) => {
        if (signal.aborted) return;
        ws.scoresByTaskId[id] = scores;
        state.progress = `Sorting ${d}/${tot} tasks with gemini-decision-2...`;
        onCue("sortTick");
        commit();
      });
      if (signal.aborted) return;
      onCue("sortComplete");
      log(`Sort: scored ${ws.tasks.length} tasks across ${ws.labels.length} categories.`);
    },
    { listId: list.id, ws }
  );
}

export function cleanDone() {
  const list = currentList();
  const ws = state.ws;
  if (!list || state.loadedListId !== list.id || state.busy) return;
  const removed = clearDoneTasks(ws);
  if (!removed) return;
  onCue("clean");
  flushPersist();
  log(`Clean: cleared ${removed} done item(s) (${ws.tasks.length} remaining).`);
}

export function toggleTask(task: TodoTask) {
  const list = currentList();
  if (!list) return;
  const ws = state.ws;
  const prevStatus = task.status;
  const prevModified = task.lastModifiedDateTime;
  const prevScores = ws.scoresByTaskId[task.id];
  const next = prevStatus === "completed" ? "notStarted" : "completed";
  void runToggle(
    task.id,
    "toggle task",
    list.id,
    ws,
    () => {
      task.status = next;
      task.lastModifiedDateTime = new Date().toISOString();
      onCue(next === "completed" ? "done" : "reopen");
      return () => {
        task.status = prevStatus;
        task.lastModifiedDateTime = prevModified;
        if (!ws.tasks.some((t) => t.id === task.id)) {
          ws.tasks = [task, ...ws.tasks];
          if (prevScores) ws.scoresByTaskId[task.id] = prevScores;
          saveWorkspace(list.id, ws);
        }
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
  const ws = state.ws;
  const prevChecked = item.isChecked;
  const next = !prevChecked;
  void runToggle(
    `${task.id}:${item.id}`,
    "toggle step",
    list.id,
    ws,
    () => {
      item.isChecked = next;
      onCue(next ? "done" : "reopen");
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

export const setCutoff = (value: number) => {
  state.ws.cutoff = value;
  commit("debounced");
};

export const setTab = (key: string) => {
  state.ws.selectedTab = key;
  commit("now");
};

export function toggleAuth() {
  if (!state.signedIn) {
    log("Auth: redirecting to Microsoft sign-in...");
    void startSignIn();
    return;
  }
  if (persistTimer !== null) flushPersist();
  abort?.abort();
  clearTokens();
  state.signedIn = false;
  clearSessionState();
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
