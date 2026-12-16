import { get, set } from "idb-keyval";
import type { ProposedLabel, TodoTask } from "./api.ts";

const IDB_SELECTED_LIST = "triage:selectedListId";
const idbListKey = (id: string) => `triage:list:${id}`;

export interface Workspace {
  tasks: TodoTask[];
  labels: ProposedLabel[];
  scoresByTaskId: Record<string, number[]>;
  cutoff: number;
  selectedTab: string;
}

export interface TabData {
  key: string;
  title: string;
  description: string;
  items: Array<{ task: TodoTask; score?: string }>;
}

export const emptyWorkspace = (): Workspace => ({
  tasks: [],
  labels: [],
  scoresByTaskId: {},
  cutoff: 0.5,
  selectedTab: "all",
});

export const getSelectedListId = () => get<string>(IDB_SELECTED_LIST).catch(() => undefined);
export const setSelectedListId = (id: string) => void set(IDB_SELECTED_LIST, id).catch(() => {});
export const saveWorkspace = (listId: string, ws: Workspace) =>
  void set(idbListKey(listId), ws).catch(() => {});

export async function loadWorkspace(listId: string): Promise<Workspace | null> {
  const saved = await get<Partial<Workspace>>(idbListKey(listId)).catch(() => undefined);
  if (!saved) return null;
  return {
    tasks: saved.tasks ?? [],
    labels: saved.labels ?? [],
    scoresByTaskId: saved.scoresByTaskId ?? {},
    cutoff: typeof saved.cutoff === "number" ? saved.cutoff : 0.5,
    selectedTab: saved.selectedTab || "all",
  };
}

export function mergeTasks(cached: TodoTask[], fresh: TodoTask[]): TodoTask[] {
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
}

export function clearDoneTasks(ws: Workspace): number {
  const prevLen = ws.tasks.length;
  ws.tasks = ws.tasks.filter((t) => t.status !== "completed");
  const removed = prevLen - ws.tasks.length;
  if (!removed) return 0;
  const keptIds = new Set(ws.tasks.map((t) => t.id));
  for (const id of Object.keys(ws.scoresByTaskId)) {
    if (!keptIds.has(id)) delete ws.scoresByTaskId[id];
  }
  return removed;
}

export function deriveTabs(ws: Workspace, isBusy: boolean): TabData[] {
  const { labels, tasks, scoresByTaskId, cutoff } = ws;
  const tabs: TabData[] = [];
  const scoresOf = (t: TodoTask) =>
    scoresByTaskId[t.id]?.length === labels.length ? scoresByTaskId[t.id] : null;

  if (labels.length > 0) {
    const scored = tasks.some((t) => scoresOf(t) !== null);
    const matched = new Set<string>();

    labels.forEach((lbl, li) => {
      const items = scored
        ? tasks
            .map((task) => ({ task, fit: scoresOf(task)?.[li] }))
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
        .filter((t) => !matched.has(t.id) && (!isBusy || scoresOf(t) !== null))
        .map((task) => {
          const s = scoresOf(task);
          return { task, maxFit: s ? Math.max(...s) : -1 };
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
