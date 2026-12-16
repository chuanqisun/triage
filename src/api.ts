import { JSONParser } from "@streamparser/json";
import { apiFetch, getAccessToken, getStoredTokens, jsonFetch } from "./auth.ts";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GEMINI_BASE = "https://generativelanguage.googleapis.com/v1beta";

export interface TodoList {
  id: string;
  displayName: string;
  wellknownListName?: string;
}

export interface ChecklistItem {
  id: string;
  displayName: string;
  isChecked: boolean;
}

export interface TodoTask {
  id: string;
  title?: string;
  status?: string;
  lastModifiedDateTime?: string;
  body?: { content?: string };
  checklistItems?: ChecklistItem[];
  "checklistItems@odata.nextLink"?: string;
}

export interface ProposedLabel {
  name: string;
  description: string;
}

// --- Microsoft Graph ---

async function graphFetch<T>(url: string, init: RequestInit = {}): Promise<T> {
  const send = (token: string) =>
    jsonFetch<T>(url, { ...init, headers: { ...init.headers, Authorization: `Bearer ${token}` } });

  try {
    return await send(await getAccessToken());
  } catch (err) {
    const status = (err as { status?: number }).status;
    if (status === 401 && getStoredTokens()?.refreshToken) {
      return await send(await getAccessToken(true));
    }
    if (status === 403 && init.method === "PATCH") {
      const granted = getStoredTokens()?.scope || "none/unknown";
      throw new Error(
        `403 (${(err as Error).message}) — granted scopes: [${granted}]. Sign out and sign in to grant Tasks.ReadWrite.`
      );
    }
    throw err;
  }
}

async function graphPages<T>(url: string, signal: AbortSignal): Promise<T[]> {
  const out: T[] = [];
  let next: string | undefined = url;
  while (next) {
    const page: { value?: T[]; "@odata.nextLink"?: string } = await graphFetch(next, { signal });
    if (page.value) out.push(...page.value);
    next = page["@odata.nextLink"];
  }
  return out;
}

const taskUrl = (listId: string, taskId: string) =>
  `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}`;

const graphPatch = <T>(url: string, body: unknown) =>
  graphFetch<T>(url, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });

export const fetchTodoLists = (signal: AbortSignal) =>
  graphPages<TodoList>(`${GRAPH_BASE}/me/todo/lists?$top=100`, signal);

export async function fetchOpenTasks(listId: string, signal: AbortSignal): Promise<TodoTask[]> {
  const filter = encodeURIComponent("status ne 'completed'");
  const url = `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(listId)}/tasks?$filter=${filter}&$top=1000&$expand=checklistItems`;
  const tasks = await graphPages<TodoTask>(url, signal);
  for (const t of tasks) {
    const next = t["checklistItems@odata.nextLink"];
    if (next) t.checklistItems = [...(t.checklistItems ?? []), ...(await graphPages<ChecklistItem>(next, signal))];
  }
  return tasks;
}

export const patchTaskStatus = (listId: string, taskId: string, status: "completed" | "notStarted") =>
  graphPatch<TodoTask>(taskUrl(listId, taskId), { status });

export const patchChecklistItem = (
  listId: string,
  taskId: string,
  itemId: string,
  isChecked: boolean
) =>
  graphPatch<{ id: string; isChecked: boolean }>(
    `${taskUrl(listId, taskId)}/checklistItems/${encodeURIComponent(itemId)}`,
    { isChecked }
  );

// --- Gemini API (Hydrogen SSE + Decisions 2) ---

const geminiInit = (apiKey: string, body: unknown, signal: AbortSignal): RequestInit => ({
  method: "POST",
  headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey },
  body: JSON.stringify(body),
  signal,
});

const formatTask = (t: TodoTask) =>
  [
    `Title: ${t.title || "(untitled)"}`,
    t.checklistItems?.length
      ? `Checklist: ${t.checklistItems.map((c) => `${c.isChecked ? "[x]" : "[ ]"} ${c.displayName}`).join("; ")}`
      : "",
    t.body?.content?.trim() ? `Notes: ${t.body.content.trim().slice(0, 500)}` : "",
  ]
    .filter(Boolean)
    .join("\n");

const LABEL_SCHEMA = {
  type: "OBJECT",
  required: ["labels"],
  properties: {
    labels: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["name", "description"],
        properties: { name: { type: "STRING" }, description: { type: "STRING" } },
      },
    },
  },
};

export async function proposeLabels(
  tasks: TodoTask[],
  apiKey: string,
  signal: AbortSignal,
  onLabel?: (label: ProposedLabel) => void
): Promise<ProposedLabel[]> {
  const prompt =
    "Analyze these to-do tasks and propose 4 to 8 clear, distinct classification labels (with a brief 1-sentence description for each) to organize them into meaningful groups.\n" +
    "Rules:\n" +
    "- Each label must have a singular, atomic focus (one clear concept per group).\n" +
    "- Never use compound group names that combine two concepts (do not use '&', 'and', '/', or commas — e.g. avoid 'Research & Learning' or 'Personal & Errands').\n" +
    "- Keep each label name to 1–2 words.\n\nTasks:\n" +
    tasks.map((t, i) => `${i + 1}. ${formatTask(t)}`).join("\n\n");

  const res = await apiFetch(
    `${GEMINI_BASE}/models/gemini-4-hydrogen:streamGenerateContent?alt=sse`,
    geminiInit(
      apiKey,
      {
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          thinkingConfig: { thinkingLevel: "low" },
          responseMimeType: "application/json",
          responseSchema: LABEL_SCHEMA,
        },
      },
      signal
    )
  );
  if (!res.body) throw new Error("Streaming response body unavailable.");

  const labels: ProposedLabel[] = [];
  const parser = new JSONParser({ paths: ["$.labels.*"], keepStack: false });
  parser.onValue = ({ value }) => {
    const v = value as Partial<ProposedLabel> | null;
    if (typeof v?.name === "string" && typeof v.description === "string") {
      const label: ProposedLabel = { name: v.name, description: v.description };
      labels.push(label);
      onLabel?.(label);
    }
  };

  const feedLine = (line: string) => {
    if (!line.startsWith("data:")) return;
    const payload = line.slice(5).trim();
    if (!payload) return;
    const chunk = JSON.parse(payload) as {
      candidates?: Array<{ content?: { parts?: Array<{ text?: string; thought?: boolean }> } }>;
    };
    for (const p of chunk.candidates?.[0]?.content?.parts ?? []) {
      if (!p.thought && p.text && !parser.isEnded) parser.write(p.text);
    }
  };

  const reader = res.body.getReader();
  const decoder = new TextDecoder();
  let buf = "";
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      buf += decoder.decode(value, { stream: true });
      const lines = buf.split(/\r?\n/);
      buf = lines.pop() ?? "";
      for (const line of lines) feedLine(line);
    }
    buf += decoder.decode();
    for (const line of buf.split(/\r?\n/)) feedLine(line);
    if (!parser.isEnded) parser.end();
  } finally {
    reader.releaseLock();
  }

  if (!labels.length) throw new Error("Hydrogen returned an empty label list.");
  return labels;
}

export async function scoreTasksAcrossLabels(
  tasks: TodoTask[],
  labels: ProposedLabel[],
  apiKey: string,
  signal: AbortSignal,
  onScore: (taskId: string, scores: number[], done: number, total: number) => void
): Promise<void> {
  const questions = Object.fromEntries(
    labels.map((l, i) => [
      `label_${i}`,
      {
        type: "noul",
        instructions: `Does this to-do task belong in the category "${l.name}" (${l.description})?`,
      },
    ])
  );

  let done = 0;
  let cursor = 0;
  const worker = async () => {
    while (cursor < tasks.length) {
      const task = tasks[cursor++];
      const res = await jsonFetch<{ answers?: Record<string, { noul?: number }> }>(
        `${GEMINI_BASE}/decisions`,
        geminiInit(apiKey, { model: "gemini-decision-2", input: formatTask(task), questions }, signal)
      );
      const scores = labels.map((_, li) => res.answers?.[`label_${li}`]?.noul ?? 0);
      onScore(task.id, scores, ++done, tasks.length);
    }
  };
  await Promise.all(Array.from({ length: Math.min(6, tasks.length) }, worker));
}
