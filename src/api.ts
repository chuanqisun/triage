import { getAccessToken, getStoredTokens, jsonFetch } from "./auth.ts";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GEMINI_BASE = "https://generativelanguage.googleapis.com/v1beta";

export interface TodoList {
  id: string;
  displayName: string;
  wellknownListName?: string;
}

export interface TodoTask {
  id: string;
  title?: string;
  status?: string;
  lastModifiedDateTime?: string;
  body?: { content?: string };
  checklistItems?: Array<{ id: string; displayName: string; isChecked: boolean }>;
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

export const fetchTodoLists = (signal: AbortSignal) =>
  graphPages<TodoList>(`${GRAPH_BASE}/me/todo/lists?$top=100`, signal);

export async function fetchOpenTasks(listId: string, signal: AbortSignal): Promise<TodoTask[]> {
  const filter = encodeURIComponent("status ne 'completed'");
  const url = `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(listId)}/tasks?$filter=${filter}&$top=1000&$expand=checklistItems`;
  const tasks = await graphPages<TodoTask>(url, signal);

  for (const t of tasks) {
    const next = t["checklistItems@odata.nextLink"];
    if (next) {
      const extra = await graphPages<NonNullable<TodoTask["checklistItems"]>[number]>(next, signal);
      t.checklistItems = [...(t.checklistItems ?? []), ...extra];
    }
  }
  return tasks;
}

export const patchTaskStatus = (
  listId: string,
  taskId: string,
  status: "completed" | "notStarted"
) =>
  graphFetch<TodoTask>(
    `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}`,
    {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status }),
    }
  );

export const patchChecklistItem = (
  listId: string,
  taskId: string,
  itemId: string,
  isChecked: boolean
) =>
  graphFetch<{ id: string; isChecked: boolean }>(
    `${GRAPH_BASE}/me/todo/lists/${encodeURIComponent(listId)}/tasks/${encodeURIComponent(taskId)}/checklistItems/${encodeURIComponent(itemId)}`,
    {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ isChecked }),
    }
  );

// --- Gemini API (Hydrogen + Decisions 2) ---

const geminiPost = <T>(path: string, apiKey: string, body: unknown, signal: AbortSignal) =>
  jsonFetch<T>(`${GEMINI_BASE}/${path}`, {
    method: "POST",
    headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey },
    body: JSON.stringify(body),
    signal,
  });

function formatTask(task: TodoTask): string {
  const lines = [`Title: ${task.title || "(untitled)"}`];
  if (task.checklistItems?.length) {
    lines.push(
      `Checklist: ${task.checklistItems.map((c) => `${c.isChecked ? "[x]" : "[ ]"} ${c.displayName}`).join("; ")}`
    );
  }
  const notes = task.body?.content?.trim();
  if (notes) lines.push(`Notes: ${notes.slice(0, 500)}`);
  return lines.join("\n");
}

export async function proposeLabels(
  tasks: TodoTask[],
  apiKey: string,
  signal: AbortSignal
): Promise<ProposedLabel[]> {
  const prompt =
    "Analyze these to-do tasks and propose 4 to 8 clear, distinct classification labels (with a brief 1-sentence description for each) to organize them into meaningful groups.\n" +
    "Rules:\n" +
    "- Each label must have a singular, atomic focus (one clear concept per group).\n" +
    "- Never use compound group names that combine two concepts (do not use '&', 'and', '/', or commas — e.g. avoid 'Research & Learning' or 'Personal & Errands').\n" +
    "- Keep each label name to 1–2 words.\n\nTasks:\n" +
    tasks.map((t, i) => `${i + 1}. ${formatTask(t)}`).join("\n\n");

  const data = await geminiPost<{
    candidates?: Array<{ content?: { parts?: Array<{ text?: string; thought?: boolean }> } }>;
  }>(
    "models/gemini-4-hydrogen:generateContent",
    apiKey,
    {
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
                properties: { name: { type: "STRING" }, description: { type: "STRING" } },
                required: ["name", "description"],
              },
            },
          },
          required: ["labels"],
        },
      },
    },
    signal
  );

  const text = data.candidates?.[0]?.content?.parts?.find((p) => !p.thought && p.text)?.text;
  if (!text) throw new Error("Hydrogen returned no label proposal.");
  const { labels } = JSON.parse(text) as { labels: ProposedLabel[] };
  if (!labels?.length) throw new Error("Hydrogen returned an empty label list.");
  return labels;
}

export async function scoreTasksAcrossLabels(
  tasks: TodoTask[],
  labels: ProposedLabel[],
  apiKey: string,
  signal: AbortSignal,
  onScore: (taskId: string, scores: number[], done: number, total: number) => void
): Promise<Record<string, number[]>> {
  const questions = Object.fromEntries(
    labels.map((l, i) => [
      `label_${i}`,
      {
        type: "noul",
        instructions: `Does this to-do task belong in the category "${l.name}" (${l.description})?`,
      },
    ])
  );

  const scoresByTaskId: Record<string, number[]> = {};
  let done = 0;
  let cursor = 0;

  const worker = async () => {
    while (cursor < tasks.length) {
      const task = tasks[cursor++];
      const res = await geminiPost<{ answers?: Record<string, { noul?: number }> }>(
        "decisions",
        apiKey,
        { model: "gemini-decision-2", input: formatTask(task), questions },
        signal
      );
      const scores = labels.map((_, li) => res.answers?.[`label_${li}`]?.noul ?? 0);
      scoresByTaskId[task.id] = scores;
      onScore(task.id, scores, ++done, tasks.length);
    }
  };

  await Promise.all(Array.from({ length: Math.min(6, tasks.length) }, worker));
  return scoresByTaskId;
}
