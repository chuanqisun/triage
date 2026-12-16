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
  listName: string;
  labels: ProposedLabel[];
  tasks: TodoTask[];
  /** scores[taskIndex][labelIndex] = calibrated probability in [0, 1] */
  scores: number[][];
}

const signInBtn = document.getElementById("signInBtn") as HTMLButtonElement;
const signOutBtn = document.getElementById("signOutBtn") as HTMLButtonElement;
const fetchListsBtn = document.getElementById("fetchListsBtn") as HTMLButtonElement;
const geminiKeyInput = document.getElementById("geminiKeyInput") as HTMLInputElement;
const authStatusEl = document.getElementById("authStatus") as HTMLParagraphElement;
const statusEl = document.getElementById("status") as HTMLParagraphElement;
const errorEl = document.getElementById("error") as HTMLDivElement;
const listsSection = document.getElementById("listsSection") as HTMLDivElement;
const groupedSection = document.getElementById("groupedSection") as HTMLDivElement;
const itemsSection = document.getElementById("itemsSection") as HTMLDivElement;

let classifyBtn: HTMLButtonElement | null = null;
let activeAbort: AbortController | null = null;
let loadedList: TodoList | null = null;
let loadedTasks: TodoTask[] = [];
let latestClassification: ClassificationResult | null = null;
let cutoffConfidence = 0.5;
let selectedGroupIndex = 0;

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  text?: string
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  return node;
}

function showError(err: unknown) {
  const message = err instanceof Error ? err.message : String(err);
  errorEl.textContent = "";
  errorEl.appendChild(el("strong", `Error: ${message}`));
}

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

function updateAuthUI() {
  const tokens = loadTokens();
  const signedIn = Boolean(tokens?.accessToken);
  signOutBtn.disabled = !signedIn;
  fetchListsBtn.disabled = !signedIn;
  if (!signedIn || !tokens) {
    authStatusEl.textContent = "Not signed in.";
    return;
  }
  const hasWrite = /\bTasks\.ReadWrite\b/i.test(tokens.scope ?? "");
  const scopeInfo = tokens.scope ? `scopes: ${tokens.scope}` : "scopes: unknown (pre-update token)";
  const writeWarning = hasWrite ? "" : " — missing Tasks.ReadWrite (click Sign in to re-consent)";
  authStatusEl.textContent = `Signed in (expires ${new Date(tokens.expiresAt).toLocaleTimeString()}, ${scopeInfo})${writeWarning}.`;
}

function updateClassifyBtn() {
  if (classifyBtn) {
    classifyBtn.disabled = loadedTasks.length === 0 || !geminiKeyInput.value.trim();
  }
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
  errorEl.textContent = "";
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

async function handleOAuthCallback(): Promise<boolean> {
  const params = new URLSearchParams(window.location.search);
  const error = params.get("error");
  const code = params.get("code");
  const state = params.get("state");

  if (!error && !code) return false;
  window.history.replaceState({}, document.title, window.location.pathname);

  if (error) {
    showError(new Error(params.get("error_description") || error));
    statusEl.textContent = "Sign-in failed.";
    return false;
  }

  const saved = sessionStorage.getItem(PKCE_KEY);
  sessionStorage.removeItem(PKCE_KEY);
  if (!saved) {
    showError(new Error("Missing PKCE session state. Try signing in again."));
    return false;
  }

  const { verifier, state: expectedState } = JSON.parse(saved) as {
    verifier: string;
    state: string;
  };
  if (state !== expectedState) {
    showError(new Error("OAuth state mismatch. Try signing in again."));
    return false;
  }

  statusEl.textContent = "Exchanging code for tokens...";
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
    updateAuthUI();
    statusEl.textContent = "Signed in.";
    return true;
  } catch (err) {
    statusEl.textContent = "Token exchange failed.";
    showError(err);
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

  statusEl.textContent = "Refreshing access token...";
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
  updateAuthUI();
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
        `403 (${graphMsg || "Forbidden"}) — granted scopes: [${granted}]. Click 'Sign in with Microsoft' to re-consent Tasks.ReadWrite.`
      );
    }
    throw new Error(graphMsg || `HTTP ${res.status}`);
  }
  return data as T;
}

function graphGet<T>(url: string, signal: AbortSignal): Promise<T> {
  return graphRequest<T>(url, { signal });
}

async function toggleTaskStatus(task: TodoTask): Promise<void> {
  if (!loadedList) return;
  const nextStatus = task.status === "completed" ? "notStarted" : "completed";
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

  errorEl.textContent = "";
  groupedSection.textContent = "";
  if (classifyBtn) classifyBtn.disabled = true;

  try {
    statusEl.textContent = `Proposing labels with gemini-4-hydrogen (low thinking) for ${loadedTasks.length} tasks...`;
    const labels = await proposeLabels(loadedTasks, apiKey, signal);

    const scores: number[][] = new Array(loadedTasks.length);
    let completed = 0;
    let nextIndex = 0;
    const concurrency = Math.min(6, loadedTasks.length);

    statusEl.textContent = `Proposed ${labels.length} labels. Classifying 0/${loadedTasks.length} tasks with gemini-decision-2...`;

    const worker = async () => {
      while (nextIndex < loadedTasks.length) {
        const idx = nextIndex++;
        scores[idx] = await scoreTaskAcrossLabels(loadedTasks[idx], labels, apiKey, signal);
        completed++;
        statusEl.textContent = `Classifying ${completed}/${loadedTasks.length} tasks with gemini-decision-2...`;
      }
    };

    await Promise.all(Array.from({ length: concurrency }, () => worker()));

    latestClassification = {
      listName: loadedList.displayName,
      labels,
      tasks: loadedTasks,
      scores,
    };
    selectedGroupIndex = 0;

    renderGroupedResults();
    statusEl.textContent = `Classified ${loadedTasks.length} tasks across ${labels.length} labels.`;
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      statusEl.textContent = "Classification failed.";
      showError(err);
    }
  } finally {
    updateClassifyBtn();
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

function renderTask(
  task: TodoTask,
  rank: number,
  scoreLabel?: string,
  extraRaw?: unknown
): HTMLLIElement {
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
    errorEl.textContent = "";
    try {
      await toggleTaskStatus(task);
      syncTaskState();
      if (latestClassification) renderGroupedResults();
      renderRawItemsList();
    } catch (err) {
      showError(err);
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

  const raw = el("details");
  raw.className = "task-raw";
  raw.appendChild(el("summary", "Raw JSON"));
  raw.addEventListener("toggle", () => {
    if (raw.open && !raw.dataset.populated) {
      raw.dataset.populated = "1";
      const payload = extraRaw ? { ...task, _classification: extraRaw } : task;
      raw.appendChild(el("pre", JSON.stringify(payload, null, 2)));
    }
  });
  li.appendChild(raw);

  return li;
}

function renderRawItemsList() {
  itemsSection.textContent = "";
  if (!loadedList) return;

  itemsSection.appendChild(el("hr"));
  itemsSection.appendChild(el("h2", `${loadedList.displayName} — ${loadedTasks.length} item(s)`));

  if (loadedTasks.length === 0) {
    itemsSection.appendChild(el("p", "(No open items.)"));
    return;
  }

  const ol = el("ol");
  ol.className = "task-list";
  loadedTasks.forEach((task, idx) => ol.appendChild(renderTask(task, idx + 1)));
  itemsSection.appendChild(ol);
}

function renderGroupedResults() {
  groupedSection.textContent = "";
  if (!latestClassification) return;

  const { listName, labels, tasks, scores } = latestClassification;

  groupedSection.appendChild(el("hr"));
  groupedSection.appendChild(el("h2", `Grouped: ${listName}`));

  const controls = el("div");
  controls.className = "group-controls";

  const tabBar = el("div");
  tabBar.className = "tab-bar";
  tabBar.setAttribute("role", "tablist");
  controls.appendChild(tabBar);

  const sliderRow = el("p");
  sliderRow.className = "slider-row";
  const labelEl = el("label", "Cutoff confidence: ");
  const slider = el("input");
  slider.type = "range";
  slider.min = "0";
  slider.max = "1";
  slider.step = "0.01";
  slider.value = String(cutoffConfidence);
  const valueSpan = el("span", cutoffConfidence.toFixed(2));
  labelEl.appendChild(slider);
  labelEl.appendChild(document.createTextNode(" "));
  labelEl.appendChild(valueSpan);
  sliderRow.appendChild(labelEl);
  controls.appendChild(sliderRow);

  groupedSection.appendChild(controls);

  const panel = el("div");
  panel.setAttribute("role", "tabpanel");
  groupedSection.appendChild(panel);

  const uncategorizedIndex = labels.length;

  const renderView = () => {
    valueSpan.textContent = cutoffConfidence.toFixed(2);

    const matchedTaskIndices = new Set<number>();
    const groupEntries = labels.map((_, labelIdx) => {
      const entries = tasks
        .map((task, taskIdx) => ({ task, taskIdx, fit: scores[taskIdx][labelIdx] }))
        .filter((e) => e.fit >= cutoffConfidence)
        .sort((a, b) => b.fit - a.fit);
      for (const e of entries) matchedTaskIndices.add(e.taskIdx);
      return entries;
    });

    const uncategorized = tasks
      .map((task, taskIdx) => ({
        task,
        taskIdx,
        fit: Math.max(...scores[taskIdx]),
      }))
      .filter((e) => !matchedTaskIndices.has(e.taskIdx))
      .sort((a, b) => b.fit - a.fit);

    // Render tabs (hover title shows label definition)
    tabBar.textContent = "";
    const tabDefs = [
      ...labels.map((lbl, idx) => ({
        idx,
        title: `${lbl.name} (${groupEntries[idx].length})`,
        description: lbl.description,
      })),
      {
        idx: uncategorizedIndex,
        title: `Uncategorized (${uncategorized.length})`,
        description: "Items whose highest fit across all labels is below the cutoff.",
      },
    ];

    for (const tab of tabDefs) {
      const btn = el("button", tab.title);
      btn.type = "button";
      btn.title = tab.description;
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", String(selectedGroupIndex === tab.idx));
      btn.addEventListener("click", () => {
        selectedGroupIndex = tab.idx;
        renderView();
      });
      tabBar.appendChild(btn);
    }

    // Render active tab panel (no repeated heading/definition)
    panel.textContent = "";
    const isUncategorized = selectedGroupIndex === uncategorizedIndex;
    const entries = isUncategorized ? uncategorized : groupEntries[selectedGroupIndex];

    if (entries.length === 0) {
      panel.appendChild(el("p", "(No items.)"));
    } else {
      const ol = el("ol");
      ol.className = "task-list";
      entries.forEach((e, idx) => {
        const allFits = Object.fromEntries(
          labels.map((l, i) => [l.name, Number(scores[e.taskIdx][i].toFixed(4))])
        );
        const scoreLabel = isUncategorized ? `max ${e.fit.toFixed(2)}` : e.fit.toFixed(2);
        ol.appendChild(renderTask(e.task, idx + 1, scoreLabel, allFits));
      });
      panel.appendChild(ol);
    }
  };

  slider.addEventListener("input", () => {
    cutoffConfidence = Number(slider.value);
    renderView();
  });

  renderView();
}

async function fetchOpenItems(list: TodoList) {
  activeAbort?.abort();
  activeAbort = new AbortController();
  const { signal } = activeAbort;

  errorEl.textContent = "";
  groupedSection.textContent = "";
  itemsSection.textContent = "";
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  updateClassifyBtn();
  statusEl.textContent = `Fetching open items for "${list.displayName}"...`;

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
    updateClassifyBtn();
    renderRawItemsList();

    statusEl.textContent = `Fetched ${tasks.length} open item(s) from "${list.displayName}".`;
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      statusEl.textContent = "Failed.";
      showError(err);
    }
  }
}

async function fetchLists() {
  activeAbort?.abort();
  activeAbort = new AbortController();

  errorEl.textContent = "";
  listsSection.textContent = "";
  groupedSection.textContent = "";
  itemsSection.textContent = "";
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  updateClassifyBtn();
  statusEl.textContent = "Fetching To Do lists...";

  try {
    const lists = await fetchAllPages<TodoList>(
      `${GRAPH_BASE}/me/todo/lists?$top=100`,
      activeAbort.signal
    );

    listsSection.appendChild(el("hr"));

    const selectRow = el("p");
    const selectLabel = el("label", "To Do List: ");
    const select = el("select");
    lists.forEach((list, idx) => {
      const opt = el("option", list.displayName);
      opt.value = String(idx);
      select.appendChild(opt);
    });
    selectLabel.appendChild(select);
    selectRow.appendChild(selectLabel);
    listsSection.appendChild(selectRow);

    const actionRow = el("p");
    const btn = el("button", "Classify");
    btn.type = "button";
    btn.addEventListener("click", classifyLoadedTasks);
    classifyBtn = btn;
    updateClassifyBtn();
    actionRow.appendChild(btn);
    listsSection.appendChild(actionRow);

    select.addEventListener("change", () => {
      const chosen = lists[Number(select.value)];
      if (chosen) fetchOpenItems(chosen);
    });

    if (lists.length > 0) {
      const defaultIdx = Math.max(
        0,
        lists.findIndex((l) => l.wellknownListName === "defaultList")
      );
      select.value = String(defaultIdx);
      await fetchOpenItems(lists[defaultIdx]);
    } else {
      statusEl.textContent = "No To Do lists found.";
    }
  } catch (err) {
    if ((err as Error).name !== "AbortError") {
      statusEl.textContent = "Failed.";
      showError(err);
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
  updateClassifyBtn();
});

signInBtn.addEventListener("click", signIn);
signOutBtn.addEventListener("click", () => {
  activeAbort?.abort();
  saveTokens(null);
  sessionStorage.removeItem(PKCE_KEY);
  listsSection.textContent = "";
  groupedSection.textContent = "";
  itemsSection.textContent = "";
  classifyBtn = null;
  loadedList = null;
  loadedTasks = [];
  latestClassification = null;
  errorEl.textContent = "";
  statusEl.textContent = "Signed out.";
  updateAuthUI();
});
fetchListsBtn.addEventListener("click", fetchLists);

updateAuthUI();
handleOAuthCallback().then((signedInFromRedirect) => {
  if (signedInFromRedirect || loadTokens()?.accessToken) {
    fetchLists();
  }
});
