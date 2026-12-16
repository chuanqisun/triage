import "./style.css";

const CLIENT_ID = "321d01ed-8253-4ba6-bb94-4e9902b4b698";
const AUTHORITY = "consumers";
const REDIRECT_URI = window.location.origin;
const SCOPES = "Tasks.ReadWrite offline_access User.Read";
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GEMINI_BASE = "https://generativelanguage.googleapis.com/v1beta";

const TOKEN_KEY = "ms_graph_oauth_tokens";
const PKCE_KEY = "ms_graph_oauth_pkce";
const GEMINI_KEY_STORAGE = "gemini_api_key";

interface StoredTokens {
  accessToken: string;
  refreshToken: string | null;
  expiresAt: number;
  scope?: string;
}

interface TodoList {
  id: string;
  displayName: string;
  wellknownListName?: string;
}

interface ChecklistItem {
  id: string;
  displayName: string;
  isChecked: boolean;
}

interface TodoTask {
  id: string;
  title?: string;
  status?: string;
  lastModifiedDateTime?: string;
  hasAttachments?: boolean;
  body?: { content?: string; contentType?: string };
  checklistItems?: ChecklistItem[];
  linkedResources?: unknown[];
  attachments?: unknown[];
  "checklistItems@odata.nextLink"?: string;
  "linkedResources@odata.nextLink"?: string;
}

interface ODataPage<T> {
  value?: T[];
  "@odata.nextLink"?: string;
}

interface ProposedLabel {
  name: string;
  description: string;
}

interface ClassificationResult {
  labels: ProposedLabel[];
  tasks: TodoTask[];
  /** scores[taskIndex][labelIndex] = calibrated probability in [0, 1] */
  scores: number[][];
}

const reloadBtn = document.getElementById("reloadBtn") as HTMLButtonElement;
const listSelect = document.getElementById("listSelect") as HTMLSelectElement;
const geminiKeyInput = document.getElementById("geminiKeyInput") as HTMLInputElement;
const classifyBtn = document.getElementById("classifyBtn") as HTMLButtonElement;
const authBtn = document.getElementById("authBtn") as HTMLButtonElement;
const tasksSection = document.getElementById("tasksSection") as HTMLDivElement;
const logDrawer = document.getElementById("logDrawer") as HTMLDetailsElement;
const logSummary = document.getElementById("logSummary") as HTMLElement;
const logList = document.getElementById("logList") as HTMLPreElement;

let activeAbort: AbortController | null = null;
let allLists: TodoList[] = [];
let loadedList: TodoList | null = null;
let loadedTasks: TodoTask[] = [];
let latestClassification: ClassificationResult | null = null;
let cutoffConfidence = 0.5;
let selectedTabKey = "all";
const logEntries: string[] = [];

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  text?: string
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  return node;
}

function log(message: string) {
  const ts = new Date().toLocaleTimeString([], { hour12: false });
  const line = `[${ts}] ${message}`;
  logEntries.push(line);
  logSummary.textContent = line;
  logList.textContent = logEntries.join("\n");
  logList.scrollTop = logList.scrollHeight;
}

function logError(context: string, err: unknown) {
  const message = err instanceof Error ? err.message : String(err);
  log(`ERROR (${context}): ${message}`);
}

logDrawer.addEventListener("toggle", () => {
  if (logDrawer.open) {
    logList.scrollTop = logList.scrollHeight;
  }
});

function loadTokens(): StoredTokens | null {
  try {
    const raw = localStorage.getItem(TOKEN_KEY);
    return raw ? (JSON.parse(raw) as StoredTokens) : null;
  } catch {
    return null;
  }
}

function saveTokens(tokens: StoredTokens | null) {
  if (tokens) localStorage.setItem(TOKEN_KEY, JSON.stringify(tokens));
  else localStorage.removeItem(TOKEN_KEY);
}

function updateControlsUI() {
  const signedIn = Boolean(loadTokens()?.accessToken);
  authBtn.textContent = signedIn ? "Sign out" : "Sign in";
  reloadBtn.disabled = !signedIn;
  listSelect.disabled = !signedIn || allLists.length === 0;
  classifyBtn.disabled = !signedIn || loadedTasks.length === 0 || !geminiKeyInput.value.trim();
}

// --- OAuth 2.0 PKCE ---

function base64Url(bytes: Uint8Array): string {
  let str = "";
  for (const b of bytes) str += String.fromCharCode(b);
  return btoa(str).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function randomString(byteLen = 32): string {
  const bytes = new Uint8Array(byteLen);
  crypto.getRandomValues(bytes);
  return base64Url(bytes);
}

async function sha256Base64Url(input: string): Promise<string> {
  const hash = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(input));
  return base64Url(new Uint8Array(hash));
}

async function postToken(params: Record<string, string>) {
  const res = await fetch(`https://login.microsoftonline.com/${AUTHORITY}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(params).toString(),
  });
  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error_description || data.error || `HTTP ${res.status}`);
  }
  return data as {
    access_token: string;
    refresh_token?: string;
    expires_in?: number;
    scope?: string;
  };
}

async function signIn() {
  log("Auth: redirecting to Microsoft sign-in...");
  const verifier = randomString(64);
  const challenge = await sha256Base64Url(verifier);
  const state = randomString(16);

  sessionStorage.setItem(PKCE_KEY, JSON.stringify({ verifier, state }));

  const params = new URLSearchParams({
    client_id: CLIENT_ID,
    response_type: "code",
    redirect_uri: REDIRECT_URI,
    response_mode: "query",
    scope: SCOPES,
    prompt: "consent",
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  });

  window.location.href = `https://login.microsoftonline.com/${AUTHORITY}/oauth2/v2.0/authorize?${params}`;
}

function signOut() {
  activeAbort?.abort();
  saveTokens(null);
  sessionStorage.removeItem(PKCE_KEY);
  allLists = [];
  listSelect.textContent = "";
  tasksSection.textContent = "";
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  selectedTabKey = "all";
  updateControlsUI();
  log("Auth: signed out.");
}

async function handleOAuthCallback(): Promise<boolean> {
  const params = new URLSearchParams(window.location.search);
  const error = params.get("error");
  const code = params.get("code");
  const state = params.get("state");

  if (!error && !code) return false;
  window.history.replaceState({}, document.title, window.location.pathname);

  if (error) {
    logError("auth", params.get("error_description") || error);
    return false;
  }

  const saved = sessionStorage.getItem(PKCE_KEY);
  sessionStorage.removeItem(PKCE_KEY);
  if (!saved) {
    logError("auth", "Missing PKCE session state. Try signing in again.");
    return false;
  }

  const { verifier, state: expectedState } = JSON.parse(saved) as {
    verifier: string;
    state: string;
  };
  if (state !== expectedState) {
    logError("auth", "OAuth state mismatch. Try signing in again.");
    return false;
  }

  log("Auth: exchanging authorization code for tokens...");
  try {
    const data = await postToken({
      client_id: CLIENT_ID,
      grant_type: "authorization_code",
      code: code!,
      redirect_uri: REDIRECT_URI,
      code_verifier: verifier,
      scope: SCOPES,
    });
    saveTokens({
      accessToken: data.access_token,
      refreshToken: data.refresh_token ?? null,
      expiresAt: Date.now() + (data.expires_in ?? 3600) * 1000,
      scope: data.scope,
    });
    updateControlsUI();
    log(`Auth: signed in (scopes: ${data.scope ?? "unknown"}).`);
    return true;
  } catch (err) {
    logError("auth", err);
    return false;
  }
}

async function getAccessToken(forceRefresh = false): Promise<string> {
  const tokens = loadTokens();
  if (!tokens?.accessToken) throw new Error("Not signed in.");

  if (!forceRefresh && Date.now() < tokens.expiresAt - 60_000) {
    return tokens.accessToken;
  }
  if (!tokens.refreshToken) {
    throw new Error("Session expired. Please sign in again.");
  }

  log("Auth: refreshing access token...");
  const data = await postToken({
    client_id: CLIENT_ID,
    grant_type: "refresh_token",
    refresh_token: tokens.refreshToken,
    scope: SCOPES,
  });

  const updated: StoredTokens = {
    accessToken: data.access_token,
    refreshToken: data.refresh_token ?? tokens.refreshToken,
    expiresAt: Date.now() + (data.expires_in ?? 3600) * 1000,
    scope: data.scope ?? tokens.scope,
  };
  saveTokens(updated);
  updateControlsUI();
  log(`Auth: token refreshed (expires ${new Date(updated.expiresAt).toLocaleTimeString()}).`);
  return updated.accessToken;
}

// --- Microsoft Graph ---

async function graphRequest<T>(
  url: string,
  options: RequestInit & { signal?: AbortSignal } = {}
): Promise<T> {
  let token = await getAccessToken(false);
  const doFetch = (t: string) =>
    fetch(url, {
      ...options,
      headers: {
        ...options.headers,
        Authorization: `Bearer ${t}`,
      },
    });

  let res = await doFetch(token);
  if (res.status === 401 && loadTokens()?.refreshToken) {
    token = await getAccessToken(true);
    res = await doFetch(token);
  }

  const data = await res.json();
  if (!res.ok) {
    const graphMsg = [data.error?.code, data.error?.message].filter(Boolean).join(": ");
    if (res.status === 403 && options.method === "PATCH") {
      const granted = loadTokens()?.scope || "none/unknown";
      throw new Error(
        `403 (${graphMsg || "Forbidden"}) — granted scopes: [${granted}]. Sign out and sign in to grant Tasks.ReadWrite.`
      );
    }
    throw new Error(graphMsg || `HTTP ${res.status}`);
  }
  return data as T;
}

function graphGet<T>(url: string, signal: AbortSignal): Promise<T> {
  return graphRequest<T>(url, { signal });
}

async function fetchAllPages<T>(initialUrl: string, signal: AbortSignal): Promise<T[]> {
  const items: T[] = [];
  let nextUrl: string | undefined = initialUrl;

  while (nextUrl) {
    const page: ODataPage<T> = await graphGet<ODataPage<T>>(nextUrl, signal);
    if (page.value) items.push(...page.value);
    nextUrl = page["@odata.nextLink"];
  }

  return items;
}

async function toggleTaskStatus(task: TodoTask): Promise<void> {
  if (!loadedList) return;
  const nextStatus = task.status === "completed" ? "notStarted" : "completed";
  const label = nextStatus === "completed" ? "done" : "open";
  const url = `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(loadedList.id)}/tasks/${encodeURIComponent(task.id)}`;
  const updated = await graphRequest<TodoTask>(url, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ status: nextStatus }),
  });
  task.status = updated.status ?? nextStatus;
  if (updated.lastModifiedDateTime) {
    task.lastModifiedDateTime = updated.lastModifiedDateTime;
  }
  log(`Marked ${label}: "${task.title || "(untitled)"}"`);
}

// --- Gemini API (Hydrogen + Decisions 2) ---

function formatTaskForModel(task: TodoTask): string {
  const parts = [`Title: ${task.title || "(untitled)"}`];
  if (task.checklistItems?.length) {
    const steps = task.checklistItems
      .map((c) => `${c.isChecked ? "[x]" : "[ ]"} ${c.displayName}`)
      .join("; ");
    parts.push(`Checklist: ${steps}`);
  }
  const notes = task.body?.content?.trim();
  if (notes) {
    parts.push(`Notes: ${notes.slice(0, 500)}`);
  }
  return parts.join("\n");
}

async function proposeLabels(
  tasks: TodoTask[],
  apiKey: string,
  signal: AbortSignal
): Promise<ProposedLabel[]> {
  const taskListText = tasks.map((t, i) => `${i + 1}. ${formatTaskForModel(t)}`).join("\n\n");
  const prompt = [
    "Analyze these to-do tasks and propose 4 to 8 clear, distinct classification labels (with a brief 1-sentence description for each) to organize them into meaningful groups.",
    "Rules:",
    "- Each label must have a singular, atomic focus (one clear concept per group).",
    "- Never use compound group names that combine two concepts (do not use '&', 'and', '/', or commas — e.g. avoid 'Research & Learning' or 'Personal & Errands').",
    "- Keep each label name to 1–2 words.",
    "",
    "Tasks:",
    taskListText,
  ].join("\n");

  const res = await fetch(`${GEMINI_BASE}/models/gemini-4-hydrogen:generateContent`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-goog-api-key": apiKey,
    },
    body: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        thinkingConfig: { thinkingLevel: "low" },
        responseMimeType: "application/json",
        responseSchema: {
          type: "OBJECT",
          properties: {
            labels: {
              type: "ARRAY",
              items: {
                type: "OBJECT",
                properties: {
                  name: { type: "STRING" },
                  description: { type: "STRING" },
                },
                required: ["name", "description"],
              },
            },
          },
          required: ["labels"],
        },
      },
    }),
    signal,
  });

  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error?.message || `Hydrogen HTTP ${res.status}`);
  }

  const parts = (data.candidates?.[0]?.content?.parts ?? []) as Array<{
    text?: string;
    thought?: boolean;
  }>;
  const text = parts.find((p) => !p.thought && p.text)?.text;
  if (!text) throw new Error("Hydrogen returned no label proposal.");

  const parsed = JSON.parse(text) as { labels: ProposedLabel[] };
  if (!Array.isArray(parsed.labels) || parsed.labels.length === 0) {
    throw new Error("Hydrogen returned an empty label list.");
  }
  return parsed.labels;
}

async function scoreTaskAcrossLabels(
  task: TodoTask,
  labels: ProposedLabel[],
  apiKey: string,
  signal: AbortSignal
): Promise<number[]> {
  const questions: Record<string, { type: "noul"; instructions: string }> = {};
  labels.forEach((lbl, idx) => {
    questions[`label_${idx}`] = {
      type: "noul",
      instructions: `Does this to-do task belong in the category "${lbl.name}" (${lbl.description})?`,
    };
  });

  const res = await fetch(`${GEMINI_BASE}/decisions`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "x-goog-api-key": apiKey,
    },
    body: JSON.stringify({
      model: "gemini-decision-2",
      input: formatTaskForModel(task),
      questions,
    }),
    signal,
  });

  const data = await res.json();
  if (!res.ok) {
    throw new Error(data.error?.message || `Decisions HTTP ${res.status}`);
  }

  const answers = (data.answers ?? {}) as Record<string, { noul?: number }>;
  return labels.map((_, idx) => answers[`label_${idx}`]?.noul ?? 0);
}

async function classifyLoadedTasks() {
  const apiKey = geminiKeyInput.value.trim();
  if (!apiKey || loadedTasks.length === 0 || !loadedList) return;

  activeAbort?.abort();
  activeAbort = new AbortController();
  const { signal } = activeAbort;

  classifyBtn.disabled = true;

  try {
    log(`Classify: proposing labels with gemini-4-hydrogen for ${loadedTasks.length} tasks...`);
    const labels = await proposeLabels(loadedTasks, apiKey, signal);
    log(`Classify: proposed ${labels.length} labels (${labels.map((l) => l.name).join(", ")}).`);

    const scores: number[][] = new Array(loadedTasks.length);
    let completed = 0;
    let nextIndex = 0;
    const concurrency = Math.min(6, loadedTasks.length);

    const worker = async () => {
      while (nextIndex < loadedTasks.length) {
        const idx = nextIndex++;
        scores[idx] = await scoreTaskAcrossLabels(loadedTasks[idx], labels, apiKey, signal);
        completed++;
        logSummary.textContent = `Classifying ${completed}/${loadedTasks.length} tasks with gemini-decision-2...`;
      }
    };

    await Promise.all(Array.from({ length: concurrency }, () => worker()));

    latestClassification = {
      labels,
      tasks: loadedTasks,
      scores,
    };
    selectedTabKey = "label_0";

    renderTasksView();
    log(`Classify: scored ${loadedTasks.length} tasks across ${labels.length} labels.`);
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      logError("classify", err);
    }
  } finally {
    updateControlsUI();
  }
}

// --- UI Rendering ---

function formatRelativeTime(iso?: string): string {
  if (!iso) return "";
  const diffMs = Date.now() - new Date(iso).getTime();
  if (Number.isNaN(diffMs)) return "";
  const sec = Math.max(0, Math.floor(diffMs / 1000));
  if (sec < 60) return "just now";
  const min = Math.floor(sec / 60);
  if (min < 60) return `${min}m ago`;
  const hr = Math.floor(min / 60);
  if (hr < 24) return `${hr}h ago`;
  const day = Math.floor(hr / 24);
  if (day < 30) return `${day}d ago`;
  const mo = Math.floor(day / 30);
  if (mo < 12) return `${mo}mo ago`;
  return `${Math.floor(day / 365)}y ago`;
}

function renderTask(task: TodoTask, rank: number, scoreLabel?: string): HTMLLIElement {
  const li = el("li");
  li.className = "task-item";

  const header = el("div");
  header.className = "task-header";

  const toggleBtn = el("button");
  toggleBtn.type = "button";
  toggleBtn.className = "done-circle";

  const rankEl = el("span", `#${rank}`);
  rankEl.className = "task-rank";

  const titleEl = el("span", task.title || "(untitled)");
  titleEl.className = "task-title";

  const timeEl = el("span");
  timeEl.className = "task-time";

  const syncTaskState = () => {
    const isDone = task.status === "completed";
    li.classList.toggle("is-done", isDone);
    toggleBtn.textContent = isDone ? "✓" : "";
    toggleBtn.setAttribute("aria-pressed", String(isDone));
    toggleBtn.title = isDone ? "Mark as open" : "Mark as done";
    timeEl.textContent = formatRelativeTime(task.lastModifiedDateTime);
    timeEl.title = task.lastModifiedDateTime
      ? `Last updated: ${new Date(task.lastModifiedDateTime).toLocaleString()}`
      : "";
  };

  toggleBtn.addEventListener("click", async () => {
    toggleBtn.disabled = true;
    try {
      await toggleTaskStatus(task);
      syncTaskState();
      renderTasksView();
    } catch (err) {
      logError("toggle task", err);
    } finally {
      toggleBtn.disabled = false;
    }
  });

  syncTaskState();

  header.appendChild(toggleBtn);
  header.appendChild(rankEl);
  if (scoreLabel) {
    const scoreEl = el("span", scoreLabel);
    scoreEl.className = "task-score";
    header.appendChild(scoreEl);
  }
  header.appendChild(titleEl);
  header.appendChild(timeEl);
  li.appendChild(header);

  if (task.checklistItems?.length) {
    const ul = el("ul");
    ul.className = "task-checklist";
    for (const c of task.checklistItems) {
      ul.appendChild(el("li", `${c.isChecked ? "[x]" : "[ ]"} ${c.displayName}`));
    }
    li.appendChild(ul);
  }

  const notes = task.body?.content?.trim();
  if (notes) {
    const pre = el("pre", notes);
    pre.className = "task-notes";
    li.appendChild(pre);
  }

  return li;
}

function renderTasksView() {
  tasksSection.textContent = "";
  if (!loadedList) return;

  const controls = el("div");
  controls.className = "group-controls";

  const tabBar = el("div");
  tabBar.className = "tab-bar";
  tabBar.setAttribute("role", "tablist");
  controls.appendChild(tabBar);

  let valueSpan: HTMLSpanElement | null = null;
  if (latestClassification) {
    const sliderRow = el("p");
    sliderRow.className = "slider-row";
    const labelEl = el("label", "Cutoff confidence: ");
    const slider = el("input");
    slider.type = "range";
    slider.min = "0";
    slider.max = "1";
    slider.step = "0.01";
    slider.value = String(cutoffConfidence);
    valueSpan = el("span", cutoffConfidence.toFixed(2));
    labelEl.appendChild(slider);
    labelEl.appendChild(document.createTextNode(" "));
    labelEl.appendChild(valueSpan);
    sliderRow.appendChild(labelEl);
    controls.appendChild(sliderRow);

    slider.addEventListener("input", () => {
      cutoffConfidence = Number(slider.value);
      renderContent();
    });
  }

  tasksSection.appendChild(controls);

  const panel = el("div");
  panel.setAttribute("role", "tabpanel");
  tasksSection.appendChild(panel);

  const renderContent = () => {
    if (valueSpan) valueSpan.textContent = cutoffConfidence.toFixed(2);

    type TabDef = { key: string; title: string; description: string };
    const tabDefs: TabDef[] = [];
    let groupEntries: Array<Array<{ task: TodoTask; taskIdx: number; fit: number }>> = [];
    let uncategorized: Array<{ task: TodoTask; taskIdx: number; fit: number }> = [];

    if (latestClassification) {
      const { labels, tasks, scores } = latestClassification;
      const matchedTaskIndices = new Set<number>();

      groupEntries = labels.map((_, labelIdx) => {
        const entries = tasks
          .map((task, taskIdx) => ({ task, taskIdx, fit: scores[taskIdx][labelIdx] }))
          .filter((e) => e.fit >= cutoffConfidence)
          .sort((a, b) => b.fit - a.fit);
        for (const e of entries) matchedTaskIndices.add(e.taskIdx);
        return entries;
      });

      uncategorized = tasks
        .map((task, taskIdx) => ({
          task,
          taskIdx,
          fit: Math.max(...scores[taskIdx]),
        }))
        .filter((e) => !matchedTaskIndices.has(e.taskIdx))
        .sort((a, b) => b.fit - a.fit);

      labels.forEach((lbl, idx) => {
        tabDefs.push({
          key: `label_${idx}`,
          title: `${lbl.name} (${groupEntries[idx].length})`,
          description: lbl.description,
        });
      });

      tabDefs.push({
        key: "uncategorized",
        title: `Uncategorized (${uncategorized.length})`,
        description: "Items whose highest fit across all labels is below the cutoff.",
      });
    }

    tabDefs.push({
      key: "all",
      title: `All (${loadedTasks.length})`,
      description: "All open items in this list (ungrouped).",
    });

    if (!tabDefs.some((t) => t.key === selectedTabKey)) {
      selectedTabKey = "all";
    }

    tabBar.textContent = "";
    for (const tab of tabDefs) {
      const btn = el("button", tab.title);
      btn.type = "button";
      btn.title = tab.description;
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", String(selectedTabKey === tab.key));
      btn.addEventListener("click", () => {
        selectedTabKey = tab.key;
        renderContent();
      });
      tabBar.appendChild(btn);
    }

    panel.textContent = "";

    if (selectedTabKey === "all") {
      if (loadedTasks.length === 0) {
        panel.appendChild(el("p", "(No open items.)"));
      } else {
        const ol = el("ol");
        ol.className = "task-list";
        loadedTasks.forEach((task, idx) => ol.appendChild(renderTask(task, idx + 1)));
        panel.appendChild(ol);
      }
      return;
    }

    const isUncategorized = selectedTabKey === "uncategorized";
    const labelIdx = isUncategorized ? -1 : Number(selectedTabKey.replace("label_", ""));
    const entries = isUncategorized ? uncategorized : groupEntries[labelIdx] ?? [];

    if (entries.length === 0) {
      panel.appendChild(el("p", "(No items.)"));
    } else {
      const ol = el("ol");
      ol.className = "task-list";
      entries.forEach((e, idx) => {
        const scoreLabel = isUncategorized ? `max ${e.fit.toFixed(2)}` : e.fit.toFixed(2);
        ol.appendChild(renderTask(e.task, idx + 1, scoreLabel));
      });
      panel.appendChild(ol);
    }
  };

  renderContent();
}

async function fetchOpenItems(list: TodoList) {
  activeAbort?.abort();
  activeAbort = new AbortController();
  const { signal } = activeAbort;

  tasksSection.textContent = "";
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  selectedTabKey = "all";
  updateControlsUI();
  log(`Fetch: loading open items for "${list.displayName}"...`);

  try {
    const listId = encodeURIComponent(list.id);
    const filter = encodeURIComponent("status ne 'completed'");
    const tasks = await fetchAllPages<TodoTask>(
      `${GRAPH_BASE}/me/todo/lists/${listId}/tasks?$filter=${filter}&$top=1000&$expand=checklistItems,linkedResources`,
      signal
    );

    for (const task of tasks) {
      if (task["checklistItems@odata.nextLink"]) {
        const extra = await fetchAllPages<ChecklistItem>(
          task["checklistItems@odata.nextLink"],
          signal
        );
        task.checklistItems = [...(task.checklistItems ?? []), ...extra];
      }
      if (task["linkedResources@odata.nextLink"]) {
        const extra = await fetchAllPages<unknown>(
          task["linkedResources@odata.nextLink"],
          signal
        );
        task.linkedResources = [...(task.linkedResources ?? []), ...extra];
      }
      if (task.hasAttachments) {
        task.attachments = await fetchAllPages<unknown>(
          `${GRAPH_BASE}/me/todo/lists/${listId}/tasks/${encodeURIComponent(task.id)}/attachments`,
          signal
        );
      }
    }

    loadedList = list;
    loadedTasks = tasks;
    updateControlsUI();
    renderTasksView();
    log(`Fetch: loaded ${tasks.length} open item(s) from "${list.displayName}".`);
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      logError("fetch items", err);
    }
  }
}

async function fetchLists() {
  activeAbort?.abort();
  activeAbort = new AbortController();

  allLists = [];
  listSelect.textContent = "";
  tasksSection.textContent = "";
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  selectedTabKey = "all";
  updateControlsUI();
  log("Fetch: loading To Do lists...");

  try {
    const lists = await fetchAllPages<TodoList>(
      `${GRAPH_BASE}/me/todo/lists?$top=100`,
      activeAbort.signal
    );

    allLists = lists;
    lists.forEach((list, idx) => {
      const opt = el("option", list.displayName);
      opt.value = String(idx);
      listSelect.appendChild(opt);
    });
    updateControlsUI();
    log(`Fetch: found ${lists.length} list(s).`);

    if (lists.length > 0) {
      const defaultIdx = Math.max(
        0,
        lists.findIndex((l) => l.wellknownListName === "defaultList")
      );
      listSelect.value = String(defaultIdx);
      await fetchOpenItems(lists[defaultIdx]);
    }
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      logError("fetch lists", err);
    }
  }
}

// --- Init ---

try {
  const savedKey = localStorage.getItem(GEMINI_KEY_STORAGE);
  if (savedKey) geminiKeyInput.value = savedKey;
} catch {
  // Ignore storage errors
}

geminiKeyInput.addEventListener("input", () => {
  const val = geminiKeyInput.value.trim();
  try {
    if (val) localStorage.setItem(GEMINI_KEY_STORAGE, val);
    else localStorage.removeItem(GEMINI_KEY_STORAGE);
  } catch {
    // Ignore storage errors
  }
  updateControlsUI();
});

reloadBtn.addEventListener("click", () => {
  if (loadedList) fetchOpenItems(loadedList);
  else fetchLists();
});

listSelect.addEventListener("change", () => {
  const chosen = allLists[Number(listSelect.value)];
  if (chosen) fetchOpenItems(chosen);
});

classifyBtn.addEventListener("click", classifyLoadedTasks);

authBtn.addEventListener("click", () => {
  if (loadTokens()?.accessToken) signOut();
  else signIn();
});

updateControlsUI();
handleOAuthCallback().then((signedInFromRedirect) => {
  const tokens = loadTokens();
  if (signedInFromRedirect || tokens?.accessToken) {
    if (!signedInFromRedirect && tokens) {
      const scopeInfo = tokens.scope ?? "unknown";
      log(
        `Auth: restored session (expires ${new Date(tokens.expiresAt).toLocaleTimeString()}, scopes: ${scopeInfo}).`
      );
    }
    fetchLists();
  } else {
    log("Auth: not signed in.");
  }
});
