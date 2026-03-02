import React, { useEffect, useMemo, useRef, useState } from "react";
import { AnimatePresence, motion } from "framer-motion";
import {
  BarChart3,
  CalendarDays,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  Flag,
  MoreHorizontal,
  Plus,
  Printer,
  Undo2,
  Upload,
  X,
  Trash2,
} from "lucide-react";
import confetti from "canvas-confetti";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";

const STORAGE_KEY = "goal-splitter:v3";
const DRAG_MIME = "application/x-goal-splitter";
const MAX_UNDO_STEPS = 100;
const DEFAULT_LEVEL: Level = "high";

type Level = "high" | "medium" | "low";
type View = "scheduler" | "stats";
type ScheduleMode = "one_off" | "weekly";

type GoalNode = {
  id: string;
  title: string;
  description: string;
  completed: boolean;
  expanded: boolean;
  importance: Level;
  urgency: Level;
  createdAt: string;
  dueAt: string | null;
  children: GoalNode[];
};

type OneOffTask = {
  id: string;
  sourceGoalId: string | null;
  title: string;
  description: string;
  importance: Level;
  urgency: Level;
  dateKey: string;
  time: string;
  completed: boolean;
  createdAt: string;
};

type RecurringTask = {
  id: string;
  sourceGoalId: string | null;
  title: string;
  description: string;
  importance: Level;
  urgency: Level;
  weekdays: number[];
  time: string;
  active: boolean;
  createdAt: string;
  endedAt?: string;
};

type Persisted = {
  goals: GoalNode[];
  weekAnchor: string;
  oneOff: OneOffTask[];
  recurring: RecurringTask[];
  recurringDone: Record<string, boolean>;
};

type BackupFile = {
  app: "goal-splitter";
  version: 1;
  exportedAt: string;
  data: Persisted;
};

type GoalDrag = {
  kind: "goal";
  goalId: string;
  title: string;
  description: string;
  importance: Level;
  urgency: Level;
};

type OneOffDrag = {
  kind: "one_off";
  taskId: string;
};

type RecurringDrag = {
  kind: "recurring";
  taskId: string;
  sourceWeekday: number;
};

type DragPayload = GoalDrag | OneOffDrag | RecurringDrag;
type GoalDropMode = "sibling" | "child";

type PromptState = {
  open: boolean;
  source: GoalDrag | null;
  dateKey: string;
  time: string;
  weekday: number;
  mode: ScheduleMode;
  title: string;
  description: string;
  importance: Level;
  urgency: Level;
  weekdays: number[];
  durationSlots: number;
};

type WeekDay = {
  date: Date;
  dateKey: string;
  weekday: number;
  label: string;
  shortDate: string;
};

type CellOneOff = {
  type: "one_off";
  task: OneOffTask;
};

type CellRecurring = {
  type: "recurring";
  task: RecurringTask;
  dateKey: string;
  weekday: number;
  completed: boolean;
};

type CellItem = CellOneOff | CellRecurring;

type CopyTemplate = {
  sourceType: "one_off" | "recurring";
  sourceGoalId: string | null;
  title: string;
  description: string;
  importance: Level;
  urgency: Level;
};

type CelebrateState = {
  id: number;
  title: string;
};

const WEEKDAY_LABELS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
const WEEKDAY_LONG = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];

const LEVEL_ORDER: Record<Level, number> = { high: 0, medium: 1, low: 2 };
const LEVEL_DOT: Record<Level, string> = { high: "bg-red-400", medium: "bg-amber-300", low: "bg-emerald-300" };
const LEVEL_LABEL: Record<Level, string> = { high: "High", medium: "Medium", low: "Low" };
const TASK_BG: Record<Level, string> = {
  high: "bg-red-500/15 border-red-500/50",
  medium: "bg-amber-500/15 border-amber-400/50",
  low: "bg-emerald-500/15 border-emerald-400/50",
};
const GOAL_TONE_BG: Record<Level, string> = {
  high: "border-red-500/55 bg-red-500/10",
  medium: "border-amber-500/55 bg-amber-500/10",
  low: "border-emerald-500/55 bg-emerald-500/10",
};

const TIME_SLOTS = Array.from({ length: 35 }).map((_, i) => {
  const total = 6 * 60 + i * 30;
  const hh = Math.floor(total / 60);
  const mm = total % 60;
  const value = `${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}`;
  return { value, label: formatTimeLabel(value) };
});

const makeId = () => `${Date.now()}-${Math.random().toString(16).slice(2)}`;

const ensureLevel = (value: unknown): Level =>
  value === "high" || value === "medium" || value === "low" ? value : "medium";

function getDateKey(date: Date): string {
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  return d.toISOString().slice(0, 10);
}

function parseDateKey(dateKey: string): Date {
  const [y, m, d] = dateKey.split("-").map(Number);
  return new Date(y, (m || 1) - 1, d || 1);
}

function addDays(date: Date, offset: number): Date {
  const d = new Date(date);
  d.setDate(d.getDate() + offset);
  return d;
}

function getStartOfWeek(date: Date): Date {
  const d = new Date(date);
  const day = d.getDay();
  const toMonday = (day + 6) % 7;
  d.setDate(d.getDate() - toMonday);
  d.setHours(0, 0, 0, 0);
  return d;
}

function getWeekdayNumber(date: Date): number {
  return ((date.getDay() + 6) % 7) + 1;
}

function formatTimeLabel(value: string): string {
  const [hh, mm] = value.split(":").map(Number);
  const suffix = hh >= 12 ? "PM" : "AM";
  const h12 = hh % 12 || 12;
  return `${h12}:${String(mm).padStart(2, "0")} ${suffix}`;
}

function getSlotRange(startTime: string, intervals: number): string[] {
  const startIndex = TIME_SLOTS.findIndex((slot) => slot.value === startTime);
  if (startIndex === -1) return [startTime];
  const cappedCount = Math.max(1, intervals);
  return TIME_SLOTS.slice(startIndex, startIndex + cappedCount).map((slot) => slot.value);
}

function formatDurationLabel(intervals: number): string {
  const totalMinutes = intervals * 30;
  const hours = Math.floor(totalMinutes / 60);
  const minutes = totalMinutes % 60;
  const intervalLabel = `${intervals} interval${intervals === 1 ? "" : "s"}`;
  const hourLabel = hours > 0 ? `${hours}h` : "";
  const minuteLabel = minutes > 0 ? `${minutes}m` : "";
  const durationLabel = [hourLabel, minuteLabel].filter(Boolean).join(" ");
  return durationLabel ? `${intervalLabel} (${durationLabel})` : intervalLabel;
}

function fromDateInputValue(value: string): string | null {
  if (!value) return null;
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return null;
  return d.toISOString();
}

function toDateInputValue(value: string | null): string {
  if (!value) return "";
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return "";
  const local = new Date(d.getTime() - d.getTimezoneOffset() * 60000);
  return local.toISOString().slice(0, 16);
}

function hydrateGoals(nodes: GoalNode[]): GoalNode[] {
  return (nodes || []).map((node) => ({
    ...node,
    description: typeof node.description === "string" ? node.description : "",
    createdAt: node.createdAt || new Date().toISOString(),
    dueAt: node.dueAt || null,
    children: hydrateGoals(node.children || []),
  }));
}

function formatTimeRemaining(ms: number): string {
  if (ms <= 0) return "Overdue";
  const minutes = Math.floor(ms / 60000);
  const weeks = Math.floor(minutes / (60 * 24 * 7));
  const days = Math.floor((minutes % (60 * 24 * 7)) / (60 * 24));
  const hours = Math.floor((minutes % (60 * 24)) / 60);
  const mins = minutes % 60;
  return `${weeks}w ${days}d ${hours}h ${mins}m left`;
}

function escapeHtml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll("\"", "&quot;")
    .replaceAll("'", "&#039;");
}

function getWeekLabel(start: Date): string {
  const end = addDays(start, 6);
  const a = start.toLocaleDateString(undefined, { day: "numeric", month: "short" });
  const b = end.toLocaleDateString(undefined, { day: "numeric", month: "short" });
  return `${a} - ${b}`;
}

function completionKey(taskId: string, dateKey: string): string {
  return `${taskId}::${dateKey}`;
}

function normalizeWeekdays(values: number[]): number[] {
  return Array.from(new Set(values.filter((v) => v >= 1 && v <= 7))).sort((a, b) => a - b);
}

function severity(importance: Level, urgency: Level): Level {
  const combined = LEVEL_ORDER[importance] + LEVEL_ORDER[urgency];
  if (combined <= 1) return "high";
  if (combined <= 3) return "medium";
  return "low";
}

function sortGoals(nodes: GoalNode[]): GoalNode[] {
  return [...nodes].sort((a, b) => {
    const imp = LEVEL_ORDER[a.importance] - LEVEL_ORDER[b.importance];
    if (imp !== 0) return imp;
    const urg = LEVEL_ORDER[a.urgency] - LEVEL_ORDER[b.urgency];
    if (urg !== 0) return urg;
    if (a.completed !== b.completed) return a.completed ? 1 : -1;
    return a.title.localeCompare(b.title);
  });
}

function updateTree(nodes: GoalNode[], id: string, updater: (node: GoalNode) => GoalNode): GoalNode[] {
  return nodes.map((node) => {
    if (node.id === id) return updater(node);
    if (node.children.length === 0) return node;
    return { ...node, children: updateTree(node.children, id, updater) };
  });
}

function removeFromTree(nodes: GoalNode[], id: string): GoalNode[] {
  return nodes
    .filter((node) => node.id !== id)
    .map((node) => ({ ...node, children: removeFromTree(node.children, id) }));
}

function findGoalLocation(
  nodes: GoalNode[],
  id: string,
  parentId: string | null = null
): { node: GoalNode; parentId: string | null } | null {
  for (const node of nodes) {
    if (node.id === id) return { node, parentId };
    const inChildren = findGoalLocation(node.children, id, node.id);
    if (inChildren) return inChildren;
  }
  return null;
}

function treeHasGoal(node: GoalNode, id: string): boolean {
  if (node.id === id) return true;
  return node.children.some((child) => treeHasGoal(child, id));
}

function detachGoal(nodes: GoalNode[], id: string): { nodes: GoalNode[]; removed: GoalNode | null } {
  let removed: GoalNode | null = null;

  const next = nodes
    .filter((node) => {
      if (node.id === id) {
        removed = node;
        return false;
      }
      return true;
    })
    .map((node) => {
      if (removed || node.children.length === 0) return node;
      const detached = detachGoal(node.children, id);
      if (!detached.removed) return node;
      removed = detached.removed;
      return { ...node, children: detached.nodes };
    });

  return { nodes: next, removed };
}

function insertGoalAsChild(nodes: GoalNode[], parentId: string, child: GoalNode): GoalNode[] {
  return nodes.map((node) => {
    if (node.id === parentId) return { ...node, expanded: true, children: [...node.children, child] };
    if (node.children.length === 0) return node;
    return { ...node, children: insertGoalAsChild(node.children, parentId, child) };
  });
}

function insertGoalAsSibling(
  nodes: GoalNode[],
  targetId: string,
  targetParentId: string | null,
  sibling: GoalNode
): GoalNode[] {
  if (targetParentId === null) {
    const index = nodes.findIndex((node) => node.id === targetId);
    if (index === -1) return [...nodes, sibling];
    const next = [...nodes];
    next.splice(index + 1, 0, sibling);
    return next;
  }

  return nodes.map((node) => {
    if (node.id === targetParentId) {
      const children = [...node.children];
      const index = children.findIndex((child) => child.id === targetId);
      if (index === -1) children.push(sibling);
      else children.splice(index + 1, 0, sibling);
      return { ...node, expanded: true, children };
    }
    if (node.children.length === 0) return node;
    return { ...node, children: insertGoalAsSibling(node.children, targetId, targetParentId, sibling) };
  });
}

function moveGoalInTree(nodes: GoalNode[], sourceId: string, targetId: string, mode: GoalDropMode): GoalNode[] {
  if (sourceId === targetId) return nodes;
  const source = findGoalLocation(nodes, sourceId);
  const target = findGoalLocation(nodes, targetId);
  if (!source || !target) return nodes;
  if (treeHasGoal(source.node, targetId)) return nodes;

  const detached = detachGoal(nodes, sourceId);
  if (!detached.removed) return nodes;

  if (mode === "child") return insertGoalAsChild(detached.nodes, targetId, detached.removed);
  return insertGoalAsSibling(detached.nodes, targetId, target.parentId, detached.removed);
}

function moveGoalToRoot(nodes: GoalNode[], sourceId: string): GoalNode[] {
  const source = findGoalLocation(nodes, sourceId);
  if (!source || source.parentId === null) return nodes;
  const detached = detachGoal(nodes, sourceId);
  if (!detached.removed) return nodes;
  return [...detached.nodes, detached.removed];
}

function addParentToGoal(
  nodes: GoalNode[],
  childId: string,
  title: string,
  importance: Level,
  urgency: Level,
  dueAt: string | null
): GoalNode[] {
  const parentId = makeId();
  const createdAt = new Date().toISOString();
  let changed = false;

  const wrap = (list: GoalNode[]): GoalNode[] =>
    list.map((node) => {
      if (node.id === childId) {
        changed = true;
        return {
          id: parentId,
          title,
          description: "",
          completed: false,
          expanded: true,
          importance,
          urgency,
          createdAt,
          dueAt,
          children: [node],
        };
      }
      if (node.children.length === 0) return node;
      return { ...node, children: wrap(node.children) };
    });

  const next = wrap(nodes);
  return changed ? next : nodes;
}

function addChild(
  nodes: GoalNode[],
  parentId: string,
  title: string,
  importance: Level,
  urgency: Level,
  dueAt: string | null
): GoalNode[] {
  return nodes.map((node) => {
    if (node.id === parentId) {
      const child: GoalNode = {
        id: makeId(),
        title,
        description: "",
        completed: false,
        expanded: true,
        importance,
        urgency,
        createdAt: new Date().toISOString(),
        dueAt,
        children: [],
      };
      return { ...node, expanded: true, children: [...node.children, child] };
    }
    if (node.children.length === 0) return node;
    return { ...node, children: addChild(node.children, parentId, title, importance, urgency, dueAt) };
  });
}

function flattenGoals(nodes: GoalNode[], depth = 0): Array<GoalNode & { depth: number }> {
  const out: Array<GoalNode & { depth: number }> = [];
  for (const node of nodes) {
    out.push({ ...node, depth });
    if (node.children.length > 0) out.push(...flattenGoals(sortGoals(node.children), depth + 1));
  }
  return out;
}

function isRecurringOnDate(task: RecurringTask, dateKey: string): boolean {
  const createdKey = task.createdAt.slice(0, 10);
  if (dateKey < createdKey) return false;
  if (!task.active && !task.endedAt) return false;
  if (task.endedAt && dateKey > task.endedAt.slice(0, 10)) return false;
  return true;
}

function parseDrag(dataTransfer: DataTransfer | null): DragPayload | null {
  if (!dataTransfer) return null;
  const raw = dataTransfer.getData(DRAG_MIME) || dataTransfer.getData("text/plain");
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw) as DragPayload;
    if (!parsed || typeof parsed !== "object" || !("kind" in parsed)) return null;
    return parsed;
  } catch {
    return null;
  }
}

function defaultGoals(): GoalNode[] {
  return [];
}

function createFallbackPersisted(): Persisted {
  return {
    goals: defaultGoals(),
    weekAnchor: getStartOfWeek(new Date()).toISOString(),
    oneOff: [],
    recurring: [],
    recurringDone: {},
  };
}

function normalizePersisted(data: Partial<Persisted>, fallback = createFallbackPersisted()): Persisted {
  const hasWeekAnchor = typeof data.weekAnchor === "string";
  const parsedAnchor = hasWeekAnchor ? new Date(data.weekAnchor as string) : null;
  const weekAnchor =
    parsedAnchor && !Number.isNaN(parsedAnchor.getTime()) ? parsedAnchor.toISOString() : fallback.weekAnchor;

  const recurringDoneRaw =
    data.recurringDone && typeof data.recurringDone === "object" ? (data.recurringDone as Record<string, unknown>) : {};
  const recurringDone = Object.fromEntries(
    Object.entries(recurringDoneRaw)
      .filter(([key]) => typeof key === "string" && key.length > 0)
      .map(([key, value]) => [key, Boolean(value)])
  );

  return {
    goals: data.goals && Array.isArray(data.goals) ? hydrateGoals(data.goals as GoalNode[]) : fallback.goals,
    weekAnchor,
    oneOff:
      data.oneOff && Array.isArray(data.oneOff)
        ? data.oneOff.map((t) => ({
            ...t,
            description: typeof t.description === "string" ? t.description : "",
          }))
        : fallback.oneOff,
    recurring:
      data.recurring && Array.isArray(data.recurring)
        ? data.recurring.map((t) => ({
            ...t,
            description: typeof t.description === "string" ? t.description : "",
            weekdays: normalizeWeekdays(t.weekdays || []),
          }))
        : fallback.recurring,
    recurringDone,
  };
}

function loadState(): Persisted {
  const fallback = createFallbackPersisted();

  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return fallback;
    const data = JSON.parse(raw) as unknown;
    if (!data || typeof data !== "object") return fallback;
    return normalizePersisted(data as Partial<Persisted>, fallback);
  } catch {
    return fallback;
  }
}

function saveState(state: Persisted) {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
  } catch {
    // ignore
  }
}

function clonePersisted(state: Persisted): Persisted {
  if (typeof structuredClone === "function") return structuredClone(state);
  return JSON.parse(JSON.stringify(state)) as Persisted;
}

export default function GoalPlannerApp() {
  const persisted = loadState();

  const [goals, setGoals] = useState<GoalNode[]>(persisted.goals);
  const [oneOff, setOneOff] = useState<OneOffTask[]>(persisted.oneOff);
  const [recurring, setRecurring] = useState<RecurringTask[]>(persisted.recurring);
  const [recurringDone, setRecurringDone] = useState<Record<string, boolean>>(persisted.recurringDone);
  const [weekStart, setWeekStart] = useState<Date>(() => getStartOfWeek(new Date(persisted.weekAnchor)));
  const [view, setView] = useState<View>("scheduler");

  const [newGoal, setNewGoal] = useState("");
  const [newGoalImp, setNewGoalImp] = useState<Level | "">(DEFAULT_LEVEL);
  const [newGoalUrg, setNewGoalUrg] = useState<Level | "">(DEFAULT_LEVEL);
  const [newGoalHasDue, setNewGoalHasDue] = useState(false);
  const [newGoalDueAt, setNewGoalDueAt] = useState("");
  const [selectedGoal, setSelectedGoal] = useState<GoalDrag | null>(null);
  const [copyTemplate, setCopyTemplate] = useState<CopyTemplate | null>(null);
  const [tableZoom, setTableZoom] = useState<number>(100);
  const [focusScheduler, setFocusScheduler] = useState<boolean>(false);
  const [draggingGoalId, setDraggingGoalId] = useState<string | null>(null);
  const [celebrate, setCelebrate] = useState<CelebrateState | null>(null);

  const [prompt, setPrompt] = useState<PromptState>({
    open: false,
    source: null,
    dateKey: "",
    time: "",
    weekday: 1,
    mode: "one_off",
    title: "",
    description: "",
    importance: DEFAULT_LEVEL,
    urgency: DEFAULT_LEVEL,
    weekdays: [1],
    durationSlots: 1,
  });

  const [activeCell, setActiveCell] = useState<string | null>(null);
  const [undoStack, setUndoStack] = useState<Persisted[]>([]);
  const isApplyingUndoRef = useRef(false);
  const lastSnapshotRef = useRef<Persisted | null>(null);
  const lastSnapshotKeyRef = useRef<string | null>(null);
  const importFileInputRef = useRef<HTMLInputElement | null>(null);

  const currentPersisted = useMemo<Persisted>(
    () => ({
      goals,
      weekAnchor: weekStart.toISOString(),
      oneOff,
      recurring,
      recurringDone,
    }),
    [goals, weekStart, oneOff, recurring, recurringDone]
  );
  const currentPersistedKey = useMemo(() => JSON.stringify(currentPersisted), [currentPersisted]);

  useEffect(() => {
    saveState(currentPersisted);
  }, [currentPersisted]);

  useEffect(() => {
    if (!lastSnapshotRef.current || !lastSnapshotKeyRef.current) {
      lastSnapshotRef.current = clonePersisted(currentPersisted);
      lastSnapshotKeyRef.current = currentPersistedKey;
      return;
    }

    if (lastSnapshotKeyRef.current === currentPersistedKey) return;

    if (isApplyingUndoRef.current) {
      isApplyingUndoRef.current = false;
      lastSnapshotRef.current = clonePersisted(currentPersisted);
      lastSnapshotKeyRef.current = currentPersistedKey;
      return;
    }

    const previous = lastSnapshotRef.current;
    setUndoStack((prev) => {
      const next = [...prev, clonePersisted(previous)];
      if (next.length > MAX_UNDO_STEPS) next.shift();
      return next;
    });

    lastSnapshotRef.current = clonePersisted(currentPersisted);
    lastSnapshotKeyRef.current = currentPersistedKey;
  }, [currentPersisted, currentPersistedKey]);

  const sortedGoals = useMemo(() => sortGoals(goals), [goals]);
  const flatGoals = useMemo(() => flattenGoals(sortedGoals), [sortedGoals]);

  const weekDays = useMemo<WeekDay[]>(() => {
    return Array.from({ length: 7 }).map((_, i) => {
      const date = addDays(weekStart, i);
      const weekday = getWeekdayNumber(date);
      return {
        date,
        dateKey: getDateKey(date),
        weekday,
        label: WEEKDAY_LABELS[weekday - 1],
        shortDate: date.toLocaleDateString(undefined, { day: "numeric", month: "short" }),
      };
    });
  }, [weekStart]);

  const recurringWeekOccurrences = useMemo(() => {
    const out: Array<{ task: RecurringTask; dateKey: string; weekday: number }> = [];
    for (const day of weekDays) {
      for (const task of recurring) {
        if (!task.weekdays.includes(day.weekday)) continue;
        if (!isRecurringOnDate(task, day.dateKey)) continue;
        out.push({ task, dateKey: day.dateKey, weekday: day.weekday });
      }
    }
    return out;
  }, [weekDays, recurring]);

  const cellMap = useMemo(() => {
    const map = new Map<string, CellItem[]>();

    for (const task of oneOff) {
      const key = `${task.dateKey}::${task.time}`;
      const bucket = map.get(key) || [];
      bucket.push({ type: "one_off", task });
      map.set(key, bucket);
    }

    for (const day of weekDays) {
      for (const task of recurring) {
        if (!task.weekdays.includes(day.weekday)) continue;
        if (!isRecurringOnDate(task, day.dateKey)) continue;
        const key = `${day.dateKey}::${task.time}`;
        const bucket = map.get(key) || [];
        bucket.push({
          type: "recurring",
          task,
          dateKey: day.dateKey,
          weekday: day.weekday,
          completed: !!recurringDone[completionKey(task.id, day.dateKey)],
        });
        map.set(key, bucket);
      }
    }

    for (const [key, bucket] of map.entries()) {
      bucket.sort((a, b) => {
        const aLevel = severity(a.task.importance, a.task.urgency);
        const bLevel = severity(b.task.importance, b.task.urgency);
        return LEVEL_ORDER[aLevel] - LEVEL_ORDER[bLevel];
      });
      map.set(key, bucket);
    }

    return map;
  }, [oneOff, recurring, recurringDone, weekDays]);

  const contentZoomPercent = Math.max(35, Math.min(100, tableZoom));
  const contentScale = contentZoomPercent / 100;
  const rowHeightPx = Math.max(12, Math.round(56 * contentScale));

  const maxDurationSlots = useMemo(() => {
    const startIndex = TIME_SLOTS.findIndex((slot) => slot.value === prompt.time);
    if (startIndex === -1) return 1;
    return TIME_SLOTS.length - startIndex;
  }, [prompt.time]);

  useEffect(() => {
    setPrompt((prev) => {
      if (prev.durationSlots <= maxDurationSlots) return prev;
      return { ...prev, durationSlots: maxDurationSlots };
    });
  }, [maxDurationSlots]);

  const weekHeaders = useMemo(
    () => weekDays.map((day) => `${day.label} ${day.shortDate}`),
    [weekDays]
  );

  const exportRows = useMemo(
    () =>
      TIME_SLOTS.map((slot) => [
        slot.label,
        ...weekDays.map((day) => {
          const items = cellMap.get(`${day.dateKey}::${slot.value}`) || [];
          if (items.length === 0) return "";
          return items
            .map((item) => {
              const kind = item.type === "recurring" ? "R" : "O";
              const done = item.type === "one_off" ? item.task.completed : item.completed;
              return `[${kind}${done ? " done" : ""}] ${item.task.title}`;
            })
            .join("\n");
        }),
      ]),
    [weekDays, cellMap]
  );

  const stats = useMemo(() => {
    const weeklyOneOff = oneOff.filter((item) => weekDays.some((day) => day.dateKey === item.dateKey));
    const weeklyOneOffDone = weeklyOneOff.filter((item) => item.completed).length;

    const weeklyRecurringTotal = recurringWeekOccurrences.length;
    const weeklyRecurringDone = recurringWeekOccurrences.filter((occ) =>
      recurringDone[completionKey(occ.task.id, occ.dateKey)]
    ).length;

    let streak = 0;
    let perfectDays = 0;
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    for (let i = 0; i < 365; i += 1) {
      const day = addDays(today, -i);
      const dateKey = getDateKey(day);
      const oneOffForDay = oneOff.filter((item) => item.dateKey === dateKey);
      const recurringForDay = recurring.filter(
        (item) => item.weekdays.includes(getWeekdayNumber(day)) && isRecurringOnDate(item, dateKey)
      );
      const total = oneOffForDay.length + recurringForDay.length;
      const done =
        oneOffForDay.filter((item) => item.completed).length +
        recurringForDay.filter((item) => recurringDone[completionKey(item.id, dateKey)]).length;

      if (total > 0 && done === total) perfectDays += 1;
    }

    for (let i = 0; i < 365; i += 1) {
      const day = addDays(today, -i);
      const dateKey = getDateKey(day);
      const oneOffForDay = oneOff.filter((item) => item.dateKey === dateKey);
      const recurringForDay = recurring.filter(
        (item) => item.weekdays.includes(getWeekdayNumber(day)) && isRecurringOnDate(item, dateKey)
      );
      const total = oneOffForDay.length + recurringForDay.length;
      if (total === 0) continue;
      const done =
        oneOffForDay.filter((item) => item.completed).length +
        recurringForDay.filter((item) => recurringDone[completionKey(item.id, dateKey)]).length;
      if (done === total) streak += 1;
      else break;
    }

    const todayKey = getDateKey(new Date());
    const todayWeekday = getWeekdayNumber(new Date());
    const now = Date.now();
    const urgentDeadlines = flatGoals
      .filter((goal) => !goal.completed && goal.dueAt)
      .map((goal) => {
        const dueTs = new Date(goal.dueAt as string).getTime();
        const createdTs = new Date(goal.createdAt).getTime();
        const totalMs = Math.max(1, dueTs - createdTs);
        const remainingMs = dueTs - now;
        const elapsedRatio = Math.max(0, Math.min(1, (now - createdTs) / totalMs));
        return {
          id: goal.id,
          title: goal.title,
          dueAt: goal.dueAt as string,
          remainingMs,
          elapsedRatio,
        };
      })
      .sort((a, b) => a.remainingMs - b.remainingMs)
      .slice(0, 8);

    return {
      goalTotal: flatGoals.length,
      goalDone: flatGoals.filter((g) => g.completed).length,
      oneOffTotal: oneOff.length,
      oneOffDone: oneOff.filter((item) => item.completed).length,
      weeklyOneOffTotal: weeklyOneOff.length,
      weeklyOneOffDone,
      weeklyRecurringTotal,
      weeklyRecurringDone,
      streak,
      perfectDays,
      pendingGoals: flatGoals.filter((g) => !g.completed),
      pendingOneOff: [...oneOff]
        .filter((item) => !item.completed)
        .sort((a, b) => `${a.dateKey} ${a.time}`.localeCompare(`${b.dateKey} ${b.time}`)),
      pendingRecurringToday: recurring.filter((item) => {
        if (!item.weekdays.includes(todayWeekday)) return false;
        if (!isRecurringOnDate(item, todayKey)) return false;
        return !recurringDone[completionKey(item.id, todayKey)];
      }),
      urgentDeadlines,
    };
  }, [flatGoals, oneOff, recurring, recurringDone, recurringWeekOccurrences, weekDays]);

  const addTopGoal = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!newGoal.trim() || !newGoalImp || !newGoalUrg) return;

    const node: GoalNode = {
      id: makeId(),
      title: newGoal.trim(),
      description: "",
      completed: false,
      expanded: true,
      importance: newGoalImp,
      urgency: newGoalUrg,
      createdAt: new Date().toISOString(),
      dueAt: newGoalHasDue ? fromDateInputValue(newGoalDueAt) : null,
      children: [],
    };

    setGoals((prev) => [...prev, node]);
    setNewGoal("");
    setNewGoalImp(DEFAULT_LEVEL);
    setNewGoalUrg(DEFAULT_LEVEL);
    setNewGoalHasDue(false);
    setNewGoalDueAt("");
  };

  const undoLastChange = () => {
    setUndoStack((prev) => {
      if (prev.length === 0) return prev;

      const previous = clonePersisted(prev[prev.length - 1]);
      isApplyingUndoRef.current = true;
      setGoals(previous.goals);
      setWeekStart(getStartOfWeek(new Date(previous.weekAnchor)));
      setOneOff(previous.oneOff);
      setRecurring(previous.recurring);
      setRecurringDone(previous.recurringDone || {});
      return prev.slice(0, -1);
    });
  };
  const canUndo = undoStack.length > 0;

  const setGoalDeadline = (goalId: string, dueAt: string | null) => {
    setGoals((prev) => updateTree(prev, goalId, (item) => ({ ...item, dueAt })));
  };

  const renameGoal = (goalId: string, title: string) => {
    setGoals((prev) => updateTree(prev, goalId, (item) => ({ ...item, title })));
  };

  const setGoalDescription = (goalId: string, description: string) => {
    setGoals((prev) => updateTree(prev, goalId, (item) => ({ ...item, description })));
  };

  const addParentAroundGoal = (
    childId: string,
    title: string,
    importance: Level,
    urgency: Level,
    dueAt: string | null
  ) => {
    setGoals((prev) => addParentToGoal(prev, childId, title, importance, urgency, dueAt));
  };

  const moveGoalInFramework = (sourceGoalId: string, targetGoalId: string, mode: GoalDropMode) => {
    setGoals((prev) => moveGoalInTree(prev, sourceGoalId, targetGoalId, mode));
  };

  const moveGoalIntoTopLevel = (sourceGoalId: string) => {
    setGoals((prev) => moveGoalToRoot(prev, sourceGoalId));
  };

  const moveOneOff = (taskId: string, dateKey: string, time: string) => {
    setOneOff((prev) => prev.map((item) => (item.id === taskId ? { ...item, dateKey, time } : item)));
  };

  const moveRecurring = (taskId: string, sourceWeekday: number, targetWeekday: number, targetTime: string) => {
    setRecurring((prev) =>
      prev.map((item) => {
        if (item.id !== taskId) return item;
        const nextDays = new Set(item.weekdays);
        nextDays.delete(sourceWeekday);
        nextDays.add(targetWeekday);
        return { ...item, weekdays: normalizeWeekdays(Array.from(nextDays)), time: targetTime };
      })
    );
  };

  const openSchedulePrompt = (source: GoalDrag | null, dateKey: string, time: string, weekday: number) => {
    setPrompt({
      open: true,
      source,
      dateKey,
      time,
      weekday,
      mode: "one_off",
      title: source?.title || "",
      description: source?.description || "",
      importance: DEFAULT_LEVEL,
      urgency: DEFAULT_LEVEL,
      weekdays: [weekday],
      durationSlots: 1,
    });
  };

  const copyToCell = (template: CopyTemplate, dateKey: string, time: string, weekday: number) => {
    if (template.sourceType === "one_off") {
      const item: OneOffTask = {
        id: makeId(),
        sourceGoalId: template.sourceGoalId,
        title: template.title,
        description: template.description,
        importance: template.importance,
        urgency: template.urgency,
        dateKey,
        time,
        completed: false,
        createdAt: new Date().toISOString(),
      };
      setOneOff((prev) => [...prev, item]);
      return;
    }

    const item: RecurringTask = {
      id: makeId(),
      sourceGoalId: template.sourceGoalId,
      title: template.title,
      description: template.description,
      importance: template.importance,
      urgency: template.urgency,
      weekdays: [weekday],
      time,
      active: true,
      createdAt: new Date().toISOString(),
    };
    setRecurring((prev) => [...prev, item]);
  };

  const dropOnCell = (event: React.DragEvent<HTMLTableCellElement>, dateKey: string, time: string, weekday: number) => {
    event.preventDefault();
    setActiveCell(null);
    const payload = parseDrag(event.dataTransfer);
    if (!payload) return;

    if (payload.kind === "goal") {
      openSchedulePrompt(payload, dateKey, time, weekday);
      return;
    }

    if (payload.kind === "one_off") {
      moveOneOff(payload.taskId, dateKey, time);
      return;
    }

    moveRecurring(payload.taskId, payload.sourceWeekday, weekday, time);
  };

  const savePrompt = (event: React.FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const title = prompt.title.trim();
    const description = prompt.description.trim();
    if (!title) return;
    const sourceGoalId = prompt.source?.goalId || null;
    const times = getSlotRange(prompt.time, prompt.durationSlots);

    if (prompt.mode === "one_off") {
      const items: OneOffTask[] = times.map((time) => ({
        id: makeId(),
        sourceGoalId,
        title,
        description,
        importance: prompt.importance,
        urgency: prompt.urgency,
        dateKey: prompt.dateKey,
        time,
        completed: false,
        createdAt: new Date().toISOString(),
      }));
      setOneOff((prev) => [...prev, ...items]);
    } else {
      const weekdays = normalizeWeekdays(prompt.weekdays.length ? prompt.weekdays : [prompt.weekday]);
      const items: RecurringTask[] = times.map((time) => ({
        id: makeId(),
        sourceGoalId,
        title,
        description,
        importance: prompt.importance,
        urgency: prompt.urgency,
        weekdays,
        time,
        active: true,
        createdAt: new Date().toISOString(),
      }));
      setRecurring((prev) => [...prev, ...items]);
    }

    setPrompt((prev) => ({ ...prev, open: false }));
  };

  const endRecurring = (taskId: string) => {
    setRecurring((prev) =>
      prev.map((item) =>
        item.id === taskId ? { ...item, active: false, endedAt: new Date().toISOString() } : item
      )
    );
  };

  const toggleRecurringDone = (taskId: string, dateKey: string) => {
    const key = completionKey(taskId, dateKey);
    const task = recurring.find((item) => item.id === taskId);
    setRecurringDone((prev) => {
      const next = { ...prev };
      if (next[key]) {
        delete next[key];
      } else {
        next[key] = true;
        if (task) triggerCelebrate(task.title);
      }
      return next;
    });
  };

  const convertOneOffToRecurring = (taskId: string, weekday: number) => {
    const source = oneOff.find((item) => item.id === taskId);
    if (!source) return;
    const recurringTask: RecurringTask = {
      id: makeId(),
      sourceGoalId: source.sourceGoalId,
      title: source.title,
      description: source.description,
      importance: source.importance,
      urgency: source.urgency,
      weekdays: [weekday],
      time: source.time,
      active: true,
      createdAt: new Date().toISOString(),
    };
    setRecurring((prev) => [...prev, recurringTask]);
    setOneOff((prev) => prev.filter((item) => item.id !== taskId));
  };

  const convertRecurringToOneOff = (taskId: string, dateKey: string) => {
    const source = recurring.find((item) => item.id === taskId);
    if (!source) return;
    const oneOffTask: OneOffTask = {
      id: makeId(),
      sourceGoalId: source.sourceGoalId,
      title: source.title,
      description: source.description,
      importance: source.importance,
      urgency: source.urgency,
      dateKey,
      time: source.time,
      completed: false,
      createdAt: new Date().toISOString(),
    };
    setOneOff((prev) => [...prev, oneOffTask]);
    endRecurring(taskId);
  };

  const recurringRate = stats.weeklyRecurringTotal
    ? Math.round((stats.weeklyRecurringDone / stats.weeklyRecurringTotal) * 100)
    : 0;
  const oneOffRate = stats.weeklyOneOffTotal
    ? Math.round((stats.weeklyOneOffDone / stats.weeklyOneOffTotal) * 100)
    : 0;
  const exportBaseName = weekDays.length ? `goal-splitter-week-${weekDays[0].dateKey}` : "goal-splitter-week";
  const backupBaseName = weekDays.length ? `goal-splitter-backup-${weekDays[0].dateKey}` : "goal-splitter-backup";

  const applyPersistedState = (state: Persisted) => {
    isApplyingUndoRef.current = true;
    setUndoStack([]);
    setGoals(state.goals);
    setOneOff(state.oneOff);
    setRecurring(state.recurring);
    setRecurringDone(state.recurringDone);
    setWeekStart(getStartOfWeek(new Date(state.weekAnchor)));
  };

  const exportBackup = () => {
    const payload: BackupFile = {
      app: "goal-splitter",
      version: 1,
      exportedAt: new Date().toISOString(),
      data: currentPersisted,
    };

    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = `${backupBaseName}.json`;
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);
    URL.revokeObjectURL(url);
  };

  const importBackup = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    if (!window.confirm("Importing backup data will replace your current local data. Continue?")) return;

    const reader = new FileReader();
    reader.onload = () => {
      try {
        const rawText = typeof reader.result === "string" ? reader.result : "";
        const parsed = JSON.parse(rawText) as unknown;
        if (!parsed || typeof parsed !== "object") throw new Error("Invalid file format.");

        let source: Partial<Persisted> | null = null;
        const backup = parsed as Partial<BackupFile>;
        if (backup.app === "goal-splitter" && backup.data && typeof backup.data === "object") {
          source = backup.data as Partial<Persisted>;
        } else {
          source = parsed as Partial<Persisted>;
        }

        const next = normalizePersisted(source);
        applyPersistedState(next);
        saveState(next);
        window.alert("Backup imported successfully.");
      } catch {
        window.alert("Could not import backup. Please choose a valid Goal Splitter JSON backup file.");
      }
    };
    reader.onerror = () => {
      window.alert("Could not read the selected file.");
    };
    reader.readAsText(file);
  };

  const triggerCelebrate = (title: string) => {
    setCelebrate({ id: Date.now(), title });
    const defaults: confetti.Options = {
      spread: 360,
      ticks: 260,
      gravity: 0.9,
      decay: 0.94,
      startVelocity: 60,
      zIndex: 9999,
    };

    confetti({ ...defaults, particleCount: 320, scalar: 1.3, origin: { x: 0.5, y: 0.5 } });
    setTimeout(() => confetti({ ...defaults, particleCount: 220, origin: { x: 0.15, y: 0.45 } }), 120);
    setTimeout(() => confetti({ ...defaults, particleCount: 220, origin: { x: 0.85, y: 0.45 } }), 220);
    setTimeout(() => confetti({ ...defaults, particleCount: 200, origin: { x: 0.5, y: 0.25 } }), 340);
    setTimeout(() => setCelebrate(null), 1800);
  };

  const downloadExcel = () => {
    const aoa: string[][] = [
      ["Goal Splitter Weekly Schedule"],
      [`Week: ${getWeekLabel(weekStart)}`],
      [],
      ["Time", ...weekHeaders],
      ...exportRows.map((row) => row.map((cell) => String(cell))),
    ];

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = [{ wch: 12 }, ...Array.from({ length: 7 }, () => ({ wch: 36 }))];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Weekly Schedule");
    XLSX.writeFile(wb, `${exportBaseName}.xlsx`);
  };

  const downloadPdf = () => {
    const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
    doc.setFontSize(14);
    doc.text("Goal Splitter Weekly Schedule", 40, 32);
    doc.setFontSize(10);
    doc.text(`Week: ${getWeekLabel(weekStart)}`, 40, 48);

    autoTable(doc, {
      startY: 60,
      head: [["Time", ...weekHeaders]],
      body: exportRows.map((row) => row.map((cell) => String(cell))),
      styles: {
        fontSize: 7,
        cellPadding: 3,
        overflow: "linebreak",
        valign: "top",
      },
      headStyles: {
        fillColor: [30, 41, 59],
        textColor: [248, 250, 252],
      },
      columnStyles: {
        0: { cellWidth: 58 },
      },
      margin: { left: 24, right: 24, bottom: 24 },
    });

    doc.save(`${exportBaseName}.pdf`);
  };

  const printSchedule = () => {
    const tableRows = exportRows
      .map((row) => {
        const [time, ...cells] = row;
        const cellsHtml = cells
          .map((cell) => `<td>${escapeHtml(String(cell)).replaceAll("\n", "<br/>")}</td>`)
          .join("");
        return `<tr><td class=\"time\">${escapeHtml(String(time))}</td>${cellsHtml}</tr>`;
      })
      .join("");

    const printWindow = window.open("", "_blank", "width=1400,height=900");
    if (!printWindow) return;

    printWindow.document.write(`
      <html>
        <head>
          <title>Weekly Schedule</title>
          <style>
            body { font-family: Arial, sans-serif; margin: 20px; color: #0f172a; }
            h1 { margin: 0 0 6px 0; font-size: 18px; }
            p { margin: 0 0 14px 0; font-size: 12px; color: #334155; }
            table { border-collapse: collapse; width: 100%; table-layout: fixed; }
            th, td { border: 1px solid #cbd5e1; padding: 4px; font-size: 9px; vertical-align: top; white-space: pre-wrap; word-break: break-word; }
            th { background: #e2e8f0; }
            .time { width: 74px; font-weight: 600; background: #f8fafc; }
          </style>
        </head>
        <body>
          <h1>Goal Splitter Weekly Schedule</h1>
          <p>Week: ${escapeHtml(getWeekLabel(weekStart))}</p>
          <table>
            <thead>
              <tr>
                <th class=\"time\">Time</th>
                ${weekHeaders.map((header) => `<th>${escapeHtml(header)}</th>`).join("")}
              </tr>
            </thead>
            <tbody>${tableRows}</tbody>
          </table>
        </body>
      </html>
    `);
    printWindow.document.close();
    printWindow.focus();
    printWindow.print();
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-950 via-blue-950 to-slate-950 text-slate-50 px-4 py-6 md:py-10">
      <div className="mx-auto w-full max-w-[1500px] rounded-3xl border border-slate-700 bg-slate-900/75 p-5 md:p-7 shadow-2xl shadow-black/50">
        <header className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
          <div>
            <h1 className="flex items-center gap-2 text-2xl font-semibold tracking-tight md:text-3xl">
              <Flag className="h-6 w-6 text-red-400" /> Goal Splitter Scheduler
            </h1>
            <p className="mt-1 text-sm text-slate-400">
              Days across the top, time on the left, drag/drop scheduling, recurring prompts, and streak stats.
            </p>
          </div>

          <div className="flex items-center gap-2">
            <div className="inline-flex items-center gap-2 rounded-xl border border-slate-700 bg-slate-900 p-1">
              <button
                type="button"
                onClick={() => setView("scheduler")}
                className={`rounded-lg px-3 py-1.5 text-sm font-medium transition ${
                  view === "scheduler" ? "bg-indigo-500 text-white" : "text-slate-300 hover:bg-slate-800"
                }`}
              >
                <CalendarDays className="mr-1 inline h-4 w-4" /> Scheduler
              </button>
              <button
                type="button"
                onClick={() => setView("stats")}
                className={`rounded-lg px-3 py-1.5 text-sm font-medium transition ${
                  view === "stats" ? "bg-indigo-500 text-white" : "text-slate-300 hover:bg-slate-800"
                }`}
              >
                <BarChart3 className="mr-1 inline h-4 w-4" /> Stats
              </button>
            </div>
            <button
              type="button"
              onClick={undoLastChange}
              disabled={!canUndo}
              className={`inline-flex items-center gap-1 rounded-xl border px-3 py-2 text-sm ${
                canUndo
                  ? "border-amber-400/50 bg-amber-500/10 text-amber-100 hover:bg-amber-500/20"
                  : "border-slate-700 bg-slate-900 text-slate-500"
              }`}
              title="Undo last change"
            >
              <Undo2 className="h-4 w-4" />
              Undo
            </button>
          </div>
        </header>

        {view === "scheduler" ? (
          <div className={`mt-6 grid grid-cols-1 gap-5 ${focusScheduler ? "" : "lg:grid-cols-[430px,1fr]"}`}>
            {!focusScheduler && (
            <section className="rounded-2xl border border-slate-700 bg-slate-900/80 overflow-hidden shadow-lg shadow-black/25">
              <div className="border-b border-slate-700 bg-slate-900/90 px-4 py-3">
                <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Framework</h2>
                <p className="text-[11px] text-slate-400">Build brackets like Uni -&gt; Courses -&gt; Tasks. Click six dots to schedule.</p>
              </div>

              <form onSubmit={addTopGoal} className="space-y-2 border-b border-slate-700 px-4 py-3">
                <input
                  className="w-full rounded-xl border border-slate-700 bg-slate-950/80 px-3 py-2 text-sm outline-none focus:border-indigo-400"
                  placeholder="Add a top-level bracket (e.g. Uni)..."
                  value={newGoal}
                  onChange={(event) => setNewGoal(event.target.value)}
                />

                <div className="flex items-center gap-2">
                  <IndicatorSelect label="Imp" value={newGoalImp} onChange={setNewGoalImp} required />
                  <IndicatorSelect label="Urg" value={newGoalUrg} onChange={setNewGoalUrg} required />
                  <button
                    type="submit"
                    disabled={!newGoal.trim() || !newGoalImp || !newGoalUrg || (newGoalHasDue && !newGoalDueAt)}
                    className={`inline-flex items-center gap-1 rounded-lg px-3 py-1.5 text-sm font-medium ${
                      !newGoal.trim() || !newGoalImp || !newGoalUrg || (newGoalHasDue && !newGoalDueAt)
                        ? "bg-slate-700 text-slate-400"
                        : "bg-indigo-500 text-white hover:bg-indigo-400"
                    }`}
                  >
                    <Plus className="h-4 w-4" /> Add
                  </button>
                </div>

                <div className="flex flex-wrap items-center gap-2 rounded-lg border border-slate-700/80 bg-slate-950/60 px-2.5 py-2 text-[11px] text-slate-300">
                  <label className="inline-flex items-center gap-1.5">
                    <input
                      type="checkbox"
                      checked={newGoalHasDue}
                      onChange={(event) => {
                        setNewGoalHasDue(event.target.checked);
                        if (!event.target.checked) setNewGoalDueAt("");
                      }}
                      className="h-3.5 w-3.5 rounded border-slate-600 bg-slate-900 text-indigo-400"
                    />
                    Add deadline
                  </label>
                  {newGoalHasDue && (
                    <input
                      type="datetime-local"
                      value={newGoalDueAt}
                      onChange={(event) => setNewGoalDueAt(event.target.value)}
                      className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-[11px] outline-none focus:border-indigo-400"
                    />
                  )}
                </div>

                <div className="rounded-lg border border-slate-700/80 bg-slate-950/70 px-2.5 py-2 text-[11px] text-slate-300">
                  {selectedGoal ? (
                    <span>
                      Selected: <span className="font-semibold text-violet-300">{selectedGoal.title}</span>
                    </span>
                  ) : (
                    "No goal selected. Click any time slot to add a one-off task."
                  )}
                </div>
              </form>

              <div className="max-h-[calc(100vh-290px)] overflow-auto custom-scroll p-3 space-y-3">
                {draggingGoalId && (
                  <div
                    onDragOver={(event) => {
                      const payload = parseDrag(event.dataTransfer);
                      if (!payload || payload.kind !== "goal") return;
                      event.preventDefault();
                      if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
                    }}
                    onDrop={(event) => {
                      event.preventDefault();
                      const payload = parseDrag(event.dataTransfer);
                      if (!payload || payload.kind !== "goal") return;
                      moveGoalIntoTopLevel(payload.goalId);
                      setDraggingGoalId(null);
                    }}
                    className="rounded-lg border border-dashed border-violet-500/60 bg-violet-500/10 px-2.5 py-2 text-[11px] text-violet-200"
                  >
                    Drop here to move dragged goal to top level
                  </div>
                )}

                {sortedGoals.length === 0 ? (
                  <div className="rounded-xl border border-dashed border-slate-700 p-4 text-center text-sm text-slate-500">
                    Add a goal to start.
                  </div>
                ) : (
                  sortedGoals.map((node) => (
                    <GoalTreeNode
                      key={node.id}
                      node={node}
                      onToggleComplete={(id) =>
                        setGoals((prev) =>
                          updateTree(prev, id, (item) => {
                            const nextCompleted = !item.completed;
                            if (nextCompleted) triggerCelebrate(item.title);
                            return { ...item, completed: nextCompleted };
                          })
                        )
                      }
                      onToggleExpand={(id) =>
                        setGoals((prev) => updateTree(prev, id, (item) => ({ ...item, expanded: !item.expanded })))
                      }
                      onDelete={(id) => setGoals((prev) => removeFromTree(prev, id))}
                      onAddChild={(id, title, imp, urg, dueAt) =>
                        setGoals((prev) => addChild(prev, id, title, imp, urg, dueAt))
                      }
                      onAddParent={(id, title, imp, urg, dueAt) =>
                        addParentAroundGoal(id, title, imp, urg, dueAt)
                      }
                      onSetIndicators={(id, imp, urg) =>
                        setGoals((prev) => updateTree(prev, id, (item) => ({ ...item, importance: imp, urgency: urg })))
                      }
                      onRename={renameGoal}
                      onSetDescription={setGoalDescription}
                      onSetDueAt={setGoalDeadline}
                      onMoveGoal={moveGoalInFramework}
                      draggingGoalId={draggingGoalId}
                      onGoalDragStart={setDraggingGoalId}
                      onGoalDragEnd={() => setDraggingGoalId(null)}
                      selectedGoalId={selectedGoal?.goalId || null}
                      onSelectGoal={(goal) =>
                        setSelectedGoal((prev) => (prev?.goalId === goal.goalId ? null : goal))
                      }
                    />
                  ))
                )}
              </div>
            </section>
            )}

            <section className="rounded-2xl border border-slate-700 bg-slate-900/80 overflow-hidden shadow-lg shadow-black/25">
              <div className="border-b border-slate-700 bg-slate-900/90 px-4 py-3">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h2 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Weekly Scheduler</h2>
                    <p className="text-[11px] text-slate-400">
                      6:00 AM to 11:00 PM in 30-minute modules. Click any cell to schedule a selected goal or add a
                      one-off task.
                    </p>
                  </div>
                  <div className="flex flex-wrap items-center justify-end gap-2 text-xs">
                    <input
                      ref={importFileInputRef}
                      type="file"
                      accept=".json,application/json"
                      onChange={importBackup}
                      className="hidden"
                    />
                    <button
                      type="button"
                      onClick={() => setFocusScheduler((prev) => !prev)}
                      className={`rounded-lg border px-2 py-1 ${focusScheduler ? "border-violet-400/60 bg-violet-500/20 text-violet-100" : "border-slate-700 bg-slate-900 text-slate-300 hover:bg-slate-800"}`}
                    >
                      {focusScheduler ? "Show framework" : "Focus schedule"}
                    </button>
                    <button
                      type="button"
                      onClick={exportBackup}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <Download className="h-3 w-3" />
                      Backup JSON
                    </button>
                    <button
                      type="button"
                      onClick={() => importFileInputRef.current?.click()}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <Upload className="h-3 w-3" />
                      Import JSON
                    </button>
                    <button
                      type="button"
                      onClick={downloadExcel}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <Download className="h-3 w-3" />
                      Excel
                    </button>
                    <button
                      type="button"
                      onClick={downloadPdf}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <Download className="h-3 w-3" />
                      PDF
                    </button>
                    <button
                      type="button"
                      onClick={printSchedule}
                      className="inline-flex items-center gap-1 rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <Printer className="h-3 w-3" />
                      Print
                    </button>
                    <button
                      type="button"
                      onClick={() => setWeekStart((prev) => getStartOfWeek(addDays(prev, -7)))}
                      className="rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <ChevronLeft className="h-3 w-3" />
                    </button>
                    <span className="rounded-lg bg-slate-800 px-2 py-1 font-medium text-slate-200">{getWeekLabel(weekStart)}</span>
                    <button
                      type="button"
                      onClick={() => setWeekStart((prev) => getStartOfWeek(addDays(prev, 7)))}
                      className="rounded-lg border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      <ChevronRight className="h-3 w-3" />
                    </button>
                  </div>
                </div>
                <div className="mt-2 flex items-center gap-2 text-[11px] text-slate-300">
                  <span className="text-slate-400">Zoom</span>
                  <input
                    type="range"
                    min={35}
                    max={100}
                    step={5}
                    value={tableZoom}
                    onChange={(event) => setTableZoom(Number(event.target.value))}
                    className="w-36 accent-violet-400"
                  />
                  <span className="w-11 text-right">{tableZoom}%</span>
                </div>
                {copyTemplate && (
                  <div className="mt-3 flex items-center justify-between gap-2 rounded-lg border border-cyan-500/40 bg-cyan-500/10 px-2.5 py-2 text-[11px] text-cyan-100">
                    <span>
                      Copy mode: <span className="font-semibold">{copyTemplate.title}</span>. Click any cell to duplicate.
                    </span>
                    <button
                      type="button"
                      onClick={() => setCopyTemplate(null)}
                      className="inline-flex items-center gap-1 rounded-md border border-cyan-400/40 px-2 py-1 text-cyan-100 hover:bg-cyan-500/20"
                    >
                      <X className="h-3 w-3" />
                      Cancel copy
                    </button>
                  </div>
                )}
              </div>

              <div className={`relative overflow-auto custom-scroll ${focusScheduler ? "max-h-[calc(100vh-170px)]" : "max-h-[calc(100vh-260px)]"}`}>
                <table className={`w-full border-separate border-spacing-0 ${focusScheduler ? "min-w-[860px]" : "min-w-[980px]"}`}>
                  <thead className="bg-slate-900/95">
                    <tr>
                      <th className="sticky left-0 top-0 z-40 w-[110px] border-b border-r border-slate-800 bg-slate-900/95 px-2 py-2 text-left text-[11px] font-semibold uppercase tracking-wide text-slate-400">
                        Time
                      </th>
                      {weekDays.map((day) => (
                        <th key={day.dateKey} className="sticky top-0 z-30 border-b border-r last:border-r-0 border-slate-800 bg-slate-900/95 px-2 py-2 text-center">
                          <div className="text-xs font-semibold uppercase tracking-wide text-slate-300">{day.label}</div>
                          <div className="text-[11px] text-slate-500">{day.shortDate}</div>
                        </th>
                      ))}
                    </tr>
                  </thead>

                  <tbody>
                    {TIME_SLOTS.map((slot) => (
                      <tr key={slot.value} style={{ height: `${rowHeightPx}px` }}>
                        <td className="sticky left-0 z-20 border-r border-b border-slate-800 bg-slate-900/95 px-2 py-2 align-top text-[11px] text-slate-400">
                          {slot.label}
                        </td>

                        {weekDays.map((day) => {
                          const key = `${day.dateKey}::${slot.value}`;
                          const items = cellMap.get(key) || [];
                          const active = activeCell === key;

                          return (
                            <td
                              key={key}
                              className={`align-top border-b border-r last:border-r-0 border-slate-800 p-1 ${
                                active
                                  ? "bg-indigo-900/35"
                                  : copyTemplate
                                  ? "bg-slate-900/45 hover:bg-cyan-950/30 cursor-copy"
                                  : selectedGoal
                                  ? "bg-slate-900/45 hover:bg-violet-950/30 cursor-pointer"
                                  : "bg-slate-950/40 hover:bg-slate-900/60 cursor-pointer"
                              }`}
                              style={{ minHeight: `${rowHeightPx}px` }}
                              onDragOver={(event) => {
                                event.preventDefault();
                                setActiveCell(key);
                                if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
                              }}
                              onDragLeave={(event) => {
                                const rel = event.relatedTarget as Node | null;
                                if (rel && event.currentTarget.contains(rel)) return;
                                setActiveCell(null);
                              }}
                              onDrop={(event) => dropOnCell(event, day.dateKey, slot.value, day.weekday)}
                              onClick={(event) => {
                                const target = event.target as HTMLElement;
                                if (target.closest("[data-scheduler-item]")) return;
                                if (copyTemplate) {
                                  copyToCell(copyTemplate, day.dateKey, slot.value, day.weekday);
                                  return;
                                }
                                openSchedulePrompt(selectedGoal, day.dateKey, slot.value, day.weekday);
                              }}
                            >
                              <div
                                className={items.length > 1 ? "space-y-1" : "h-full"}
                                style={{ zoom: `${contentZoomPercent}%` }}
                              >
                                <AnimatePresence initial={false}>
                                  {items.map((item) => (
                                    <SchedulerCard
                                      key={item.type === "one_off" ? item.task.id : `${item.task.id}::${item.dateKey}`}
                                      item={item}
                                      fillSlot={items.length === 1}
                                      onToggleOneOff={(id) =>
                                        setOneOff((prev) =>
                                          prev.map((task) => {
                                            if (task.id !== id) return task;
                                            const nextCompleted = !task.completed;
                                            if (nextCompleted) triggerCelebrate(task.title);
                                            return { ...task, completed: nextCompleted };
                                          })
                                        )
                                      }
                                      onToggleRecurring={toggleRecurringDone}
                                      onRemoveOneOff={(id) => setOneOff((prev) => prev.filter((task) => task.id !== id))}
                                      onEndRecurring={endRecurring}
                                      onConvertOneOffToRecurring={convertOneOffToRecurring}
                                      onConvertRecurringToOneOff={convertRecurringToOneOff}
                                      onSetOneOffDescription={(id, description) =>
                                        setOneOff((prev) =>
                                          prev.map((task) => (task.id === id ? { ...task, description } : task))
                                        )
                                      }
                                      onSetRecurringDescription={(id, description) =>
                                        setRecurring((prev) =>
                                          prev.map((task) => (task.id === id ? { ...task, description } : task))
                                        )
                                      }
                                      onCopyItem={(source) => {
                                        setCopyTemplate((prev) => {
                                          if (
                                            prev &&
                                            prev.sourceType === source.sourceType &&
                                            prev.title === source.title &&
                                            prev.description === source.description &&
                                            prev.sourceGoalId === source.sourceGoalId &&
                                            prev.importance === source.importance &&
                                            prev.urgency === source.urgency
                                          ) {
                                            return null;
                                          }
                                          return source;
                                        });
                                      }}
                                    />
                                  ))}
                                </AnimatePresence>
                              </div>
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        ) : (
          <StatsPanel stats={stats} recurringRate={recurringRate} oneOffRate={oneOffRate} />
        )}
      </div>

      <AnimatePresence>
        {celebrate && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="pointer-events-none fixed inset-0 z-[9998] flex items-center justify-center bg-gradient-to-br from-violet-900/40 via-fuchsia-800/30 to-cyan-900/40"
          >
            <motion.div
              initial={{ scale: 0.5, rotate: -8, opacity: 0 }}
              animate={{ scale: 1, rotate: 0, opacity: 1 }}
              exit={{ scale: 0.8, opacity: 0 }}
              transition={{ type: "spring", stiffness: 280, damping: 18 }}
              className="rounded-3xl border border-violet-200/70 bg-white/95 px-10 py-8 text-center shadow-2xl shadow-fuchsia-500/40"
            >
              <motion.div
                initial={{ scale: 0.7 }}
                animate={{ scale: [1, 1.12, 1] }}
                transition={{ duration: 0.7, repeat: 1 }}
                className="text-5xl md:text-7xl font-black tracking-tight text-transparent bg-clip-text bg-gradient-to-r from-fuchsia-600 via-violet-600 to-cyan-600"
              >
                CONGRATS
              </motion.div>
              <div className="mt-2 text-base md:text-xl font-semibold text-slate-800">
                You crushed: {celebrate.title}
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>

      <AnimatePresence>
        {prompt.open && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/80 p-4"
            onClick={() => setPrompt((prev) => ({ ...prev, open: false }))}
          >
            <motion.form
              initial={{ opacity: 0, y: 12, scale: 0.98 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: 12, scale: 0.98 }}
              transition={{ type: "spring", stiffness: 260, damping: 24 }}
              onClick={(event) => event.stopPropagation()}
              onSubmit={savePrompt}
              className="w-full max-w-lg rounded-2xl border border-slate-700 bg-slate-900 p-4 md:p-5"
            >
              <h3 className="text-lg font-semibold text-slate-100">Schedule Task</h3>
              <p className="mt-1 text-sm text-slate-400">
                Choose one-off or weekly. Duration auto-fills the next time slots.
              </p>

              <div className="mt-4 space-y-3">
                <label className="block">
                  <span className="mb-1 block text-xs uppercase tracking-wide text-slate-400">Task Name</span>
                  <input
                    value={prompt.title}
                    onChange={(event) => setPrompt((prev) => ({ ...prev, title: event.target.value }))}
                    className="w-full rounded-xl border border-slate-700 bg-slate-950/80 px-3 py-2 text-sm outline-none focus:border-indigo-400"
                  />
                </label>

                <label className="block">
                  <span className="mb-1 block text-xs uppercase tracking-wide text-slate-400">Description (Optional)</span>
                  <textarea
                    value={prompt.description}
                    onChange={(event) => setPrompt((prev) => ({ ...prev, description: event.target.value }))}
                    rows={3}
                    className="w-full rounded-xl border border-slate-700 bg-slate-950/80 px-3 py-2 text-sm outline-none focus:border-indigo-400"
                    placeholder="Add extra information for this scheduled item..."
                  />
                </label>

                <div className="flex items-center gap-2">
                  <IndicatorSelect
                    label="Importance"
                    value={prompt.importance}
                    onChange={(value) => setPrompt((prev) => ({ ...prev, importance: ensureLevel(value) }))}
                  />
                  <IndicatorSelect
                    label="Urgency"
                    value={prompt.urgency}
                    onChange={(value) => setPrompt((prev) => ({ ...prev, urgency: ensureLevel(value) }))}
                  />
                </div>

                <div className="space-y-2">
                  <span className="block text-xs uppercase tracking-wide text-slate-400">Task Type</span>
                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      onClick={() => setPrompt((prev) => ({ ...prev, mode: "one_off" }))}
                      className={`rounded-xl border px-3 py-2 text-sm ${
                        prompt.mode === "one_off"
                          ? "border-indigo-400 bg-indigo-500/20 text-indigo-100"
                          : "border-slate-700 bg-slate-950/70 text-slate-300"
                      }`}
                    >
                      Goal (One-off)
                    </button>
                    <button
                      type="button"
                      onClick={() => setPrompt((prev) => ({ ...prev, mode: "weekly" }))}
                      className={`rounded-xl border px-3 py-2 text-sm ${
                        prompt.mode === "weekly"
                          ? "border-indigo-400 bg-indigo-500/20 text-indigo-100"
                          : "border-slate-700 bg-slate-950/70 text-slate-300"
                      }`}
                    >
                      Recurring Weekly
                    </button>
                  </div>
                </div>

                <label className="block">
                  <span className="mb-1 block text-xs uppercase tracking-wide text-slate-400">Duration</span>
                  <select
                    value={prompt.durationSlots}
                    onChange={(event) =>
                      setPrompt((prev) => ({
                        ...prev,
                        durationSlots: Math.max(1, Number(event.target.value) || 1),
                      }))
                    }
                    className="w-full rounded-xl border border-slate-700 bg-slate-950/80 px-3 py-2 text-sm outline-none focus:border-indigo-400"
                  >
                    {Array.from({ length: maxDurationSlots }, (_, i) => i + 1).map((intervals) => (
                      <option key={intervals} value={intervals}>
                        {formatDurationLabel(intervals)}
                      </option>
                    ))}
                  </select>
                  <span className="mt-1 block text-[11px] text-slate-500">
                    Starts at this slot and fills the following slot(s) automatically.
                  </span>
                </label>

                {prompt.mode === "weekly" && (
                  <div>
                    <span className="mb-2 block text-xs uppercase tracking-wide text-slate-400">Repeat On Days</span>
                    <div className="grid grid-cols-4 gap-2">
                      {WEEKDAY_LABELS.map((label, index) => {
                        const weekday = index + 1;
                        const selected = prompt.weekdays.includes(weekday);
                        return (
                          <button
                            key={label}
                            type="button"
                            onClick={() => {
                              setPrompt((prev) => {
                                const has = prev.weekdays.includes(weekday);
                                const next = has
                                  ? prev.weekdays.filter((day) => day !== weekday)
                                  : [...prev.weekdays, weekday];
                                return { ...prev, weekdays: normalizeWeekdays(next.length ? next : [weekday]) };
                              });
                            }}
                            className={`rounded-lg border px-2 py-1 text-xs ${
                              selected
                                ? "border-indigo-400 bg-indigo-500/20 text-indigo-100"
                                : "border-slate-700 bg-slate-950/70 text-slate-300"
                            }`}
                          >
                            {label}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                )}

                <div className="rounded-xl border border-slate-700 bg-slate-950/60 px-3 py-2 text-xs text-slate-400">
                  <div>
                    Time: <span className="text-slate-200">{formatTimeLabel(prompt.time)}</span>
                  </div>
                  <div>
                    Day: <span className="text-slate-200">{WEEKDAY_LONG[prompt.weekday - 1]}</span>
                  </div>
                </div>
              </div>

              <div className="mt-4 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setPrompt((prev) => ({ ...prev, open: false }))}
                  className="rounded-lg border border-slate-700 bg-slate-900 px-3 py-1.5 text-sm text-slate-300 hover:bg-slate-800"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="rounded-lg bg-indigo-500 px-3 py-1.5 text-sm font-medium text-white hover:bg-indigo-400"
                >
                  Save
                </button>
              </div>
            </motion.form>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

function SchedulerCard({
  item,
  fillSlot,
  onToggleOneOff,
  onToggleRecurring,
  onRemoveOneOff,
  onEndRecurring,
  onConvertOneOffToRecurring,
  onConvertRecurringToOneOff,
  onSetOneOffDescription,
  onSetRecurringDescription,
  onCopyItem,
}: {
  item: CellItem;
  fillSlot?: boolean;
  onToggleOneOff: (taskId: string) => void;
  onToggleRecurring: (taskId: string, dateKey: string) => void;
  onRemoveOneOff: (taskId: string) => void;
  onEndRecurring: (taskId: string) => void;
  onConvertOneOffToRecurring: (taskId: string, weekday: number) => void;
  onConvertRecurringToOneOff: (taskId: string, dateKey: string) => void;
  onSetOneOffDescription: (taskId: string, description: string) => void;
  onSetRecurringDescription: (taskId: string, description: string) => void;
  onCopyItem: (template: CopyTemplate) => void;
}) {
  const task = item.task;
  const done = item.type === "one_off" ? task.completed : item.completed;
  const tone = severity(task.importance, task.urgency);
  const [menuOpen, setMenuOpen] = useState(false);
  const [editingDescription, setEditingDescription] = useState(false);
  const [descriptionDraft, setDescriptionDraft] = useState(task.description);
  const [showDescriptionModal, setShowDescriptionModal] = useState(false);
  const modalDescriptionRef = useRef<HTMLTextAreaElement | null>(null);
  const hasDescription = task.description.trim().length > 0;

  useEffect(() => {
    if (!menuOpen) return;
    const closeMenu = () => setMenuOpen(false);
    window.addEventListener("click", closeMenu);
    return () => window.removeEventListener("click", closeMenu);
  }, [menuOpen]);

  useEffect(() => {
    setDescriptionDraft(task.description);
    if (!task.description.trim()) setShowDescriptionModal(false);
  }, [task.description]);

  const saveDescription = () => {
    const next = descriptionDraft.trim();
    if (item.type === "one_off") onSetOneOffDescription(task.id, next);
    else onSetRecurringDescription(task.id, next);
    setEditingDescription(false);
  };

  return (
    <motion.div
      layout
      initial={{ opacity: 0, y: 6, scale: 0.98 }}
      animate={{ opacity: 1, y: 0, scale: 1 }}
      exit={{ opacity: 0, y: -6, scale: 0.98 }}
      draggable={!editingDescription}
      data-scheduler-item
      onDragStart={(event) => {
        setMenuOpen(false);
        const payload: DragPayload =
          item.type === "one_off"
            ? { kind: "one_off", taskId: task.id }
            : { kind: "recurring", taskId: task.id, sourceWeekday: item.weekday };
        const raw = JSON.stringify(payload);
        if (event.dataTransfer) {
          event.dataTransfer.setData(DRAG_MIME, raw);
          event.dataTransfer.setData("text/plain", raw);
          event.dataTransfer.effectAllowed = "move";
        }
      }}
      className={`relative rounded-lg border px-2 py-1.5 text-[12px] ${
        fillSlot ? "h-full" : ""
      } ${
        done ? "border-emerald-400/60 bg-emerald-500/25" : TASK_BG[tone]
      }`}
    >
      <div className="flex items-start gap-1.5">
        <button
          type="button"
          onClick={(event) => {
            event.stopPropagation();
            if (item.type === "one_off") onToggleOneOff(task.id);
            else onToggleRecurring(task.id, item.dateKey);
          }}
          className="mt-0.5 rounded-full text-slate-200/80 hover:text-emerald-200"
        >
          <CheckCircle2 className="h-4 w-4" strokeWidth={done ? 2.6 : 1.7} fill={done ? "rgb(16 185 129)" : "transparent"} />
        </button>

        <div className="min-w-0 flex-1">
          <div className={`font-medium whitespace-normal break-words leading-snug ${done ? "line-through text-emerald-100" : "text-slate-100"}`}>
            {task.title}
          </div>
          {editingDescription ? (
            <form
              onSubmit={(event) => {
                event.preventDefault();
                event.stopPropagation();
                saveDescription();
              }}
              className="mt-1.5 space-y-1"
            >
              <textarea
                value={descriptionDraft}
                onChange={(event) => setDescriptionDraft(event.target.value)}
                rows={3}
                className="w-full rounded-md border border-slate-600 bg-slate-950/80 px-2 py-1 text-[11px] text-slate-100 outline-none focus:border-indigo-400"
                placeholder="Add more information..."
              />
              <div className="flex items-center gap-1">
                <button
                  type="submit"
                  className="rounded-md bg-emerald-500/80 px-2 py-0.5 text-[10px] text-white hover:bg-emerald-400"
                >
                  Save description
                </button>
                <button
                  type="button"
                  onClick={(event) => {
                    event.stopPropagation();
                    setDescriptionDraft(task.description);
                    setEditingDescription(false);
                  }}
                  className="rounded-md border border-slate-600 px-2 py-0.5 text-[10px] text-slate-200 hover:bg-slate-800"
                >
                  Cancel
                </button>
              </div>
            </form>
          ) : hasDescription ? (
            <button
              type="button"
              onClick={(event) => {
                event.stopPropagation();
                setShowDescriptionModal(true);
              }}
              className="mt-1 rounded-md border border-cyan-400/35 bg-cyan-500/10 px-1.5 py-0.5 text-[10px] text-cyan-100 hover:bg-cyan-500/20"
            >
              See more
            </button>
          ) : null}
        </div>

        <button
          type="button"
          onClick={(event) => {
            event.stopPropagation();
            setMenuOpen((prev) => !prev);
          }}
          className="rounded-md border border-slate-600 p-1 text-slate-200 hover:border-slate-400 hover:bg-slate-900"
          title="Task actions"
        >
          <MoreHorizontal className="h-3.5 w-3.5" />
        </button>

        <AnimatePresence>
          {menuOpen && (
            <motion.div
              initial={{ opacity: 0, y: -4, scale: 0.98 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: -4, scale: 0.98 }}
              transition={{ duration: 0.12 }}
              className="absolute right-0 top-6 z-30 w-44 rounded-lg border border-slate-600 bg-slate-900/95 p-1 text-[11px] shadow-lg shadow-black/40"
              onClick={(event) => event.stopPropagation()}
            >
              <button
                type="button"
                onClick={(event) => {
                  event.stopPropagation();
                  onCopyItem({
                    sourceType: item.type,
                    sourceGoalId: task.sourceGoalId,
                    title: task.title,
                    description: task.description,
                    importance: task.importance,
                    urgency: task.urgency,
                  });
                  setMenuOpen(false);
                }}
                className="flex w-full items-center gap-1.5 rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-cyan-200"
              >
                <Copy className="h-3 w-3" />
                Copy to another slot
              </button>
              <button
                type="button"
                onClick={(event) => {
                  event.stopPropagation();
                  setShowDescriptionModal(false);
                  setEditingDescription((prev) => {
                    const next = !prev;
                    if (!next) setDescriptionDraft(task.description);
                    return next;
                  });
                  setMenuOpen(false);
                }}
                className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-cyan-200"
              >
                {editingDescription ? "Close description editor" : hasDescription ? "Edit description" : "Add description"}
              </button>
              {hasDescription && (
                <button
                  type="button"
                  onClick={(event) => {
                    event.stopPropagation();
                    setEditingDescription(false);
                    setShowDescriptionModal(true);
                    setMenuOpen(false);
                  }}
                  className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-cyan-200"
                >
                  See description
                </button>
              )}

              {item.type === "one_off" ? (
                <>
                  <button
                    type="button"
                    onClick={(event) => {
                      event.stopPropagation();
                      onConvertOneOffToRecurring(task.id, getWeekdayNumber(parseDateKey(task.dateKey)));
                      setMenuOpen(false);
                    }}
                    className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-indigo-200"
                  >
                    Convert to weekly
                  </button>
                  <button
                    type="button"
                    onClick={(event) => {
                      event.stopPropagation();
                      onRemoveOneOff(task.id);
                      setMenuOpen(false);
                    }}
                    className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-rose-200"
                  >
                    Remove
                  </button>
                </>
              ) : (
                <>
                  <button
                    type="button"
                    onClick={(event) => {
                      event.stopPropagation();
                      onConvertRecurringToOneOff(task.id, item.dateKey);
                      setMenuOpen(false);
                    }}
                    className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-indigo-200"
                  >
                    Convert to one-off
                  </button>
                  <button
                    type="button"
                    onClick={(event) => {
                      event.stopPropagation();
                      onEndRecurring(task.id);
                      setMenuOpen(false);
                    }}
                    className="w-full rounded-md px-2 py-1 text-left text-slate-200 hover:bg-slate-800 hover:text-rose-200"
                  >
                    End recurring
                  </button>
                </>
              )}
            </motion.div>
          )}
        </AnimatePresence>
      </div>

      <AnimatePresence>
        {showDescriptionModal && hasDescription && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/80 p-4"
            onClick={(event) => {
              event.stopPropagation();
              setShowDescriptionModal(false);
            }}
          >
            <motion.div
              initial={{ opacity: 0, y: 10, scale: 0.98 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: 10, scale: 0.98 }}
              transition={{ type: "spring", stiffness: 260, damping: 24 }}
              onClick={(event) => event.stopPropagation()}
              className="w-full max-w-lg rounded-2xl border border-slate-700 bg-slate-900 p-4 md:p-5"
            >
              <div className="flex items-start justify-between gap-2">
                <h3 className="text-base font-semibold text-slate-100">{task.title}</h3>
                <button
                  type="button"
                  onClick={() => setShowDescriptionModal(false)}
                  className="rounded-md border border-slate-700 p-1 text-slate-300 hover:bg-slate-800"
                  aria-label="Close scheduler description"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
              <div className="mt-3 space-y-2">
                <textarea
                  ref={modalDescriptionRef}
                  value={descriptionDraft}
                  onChange={(event) => setDescriptionDraft(event.target.value)}
                  rows={10}
                  className="w-full max-h-[60vh] rounded-xl border border-slate-700 bg-slate-950/70 px-3 py-2 text-sm text-slate-200 outline-none focus:border-indigo-400 custom-scroll"
                />
                <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-400">
                  <span>Select text to highlight and copy.</span>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        modalDescriptionRef.current?.focus();
                        modalDescriptionRef.current?.select();
                      }}
                      className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      Select all
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        void navigator.clipboard.writeText(descriptionDraft).catch(() => {});
                      }}
                      className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      Copy
                    </button>
                  </div>
                </div>
              </div>
              <div className="mt-4 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => saveDescription()}
                  disabled={descriptionDraft.trim() === task.description}
                  className={`rounded-lg px-3 py-1.5 text-sm ${
                    descriptionDraft.trim() === task.description
                      ? "border border-slate-700 bg-slate-900 text-slate-500"
                      : "bg-emerald-500/80 text-white hover:bg-emerald-400"
                  }`}
                >
                  Save changes
                </button>
                <button
                  type="button"
                  onClick={() => setShowDescriptionModal(false)}
                  className="rounded-lg border border-slate-700 bg-slate-900 px-3 py-1.5 text-sm text-slate-300 hover:bg-slate-800"
                >
                  Close
                </button>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>
    </motion.div>
  );
}

function GoalTreeNode({
  node,
  onToggleComplete,
  onToggleExpand,
  onDelete,
  onAddChild,
  onAddParent,
  onSetIndicators,
  onRename,
  onSetDescription,
  onSetDueAt,
  onMoveGoal,
  draggingGoalId,
  onGoalDragStart,
  onGoalDragEnd,
  selectedGoalId,
  onSelectGoal,
}: {
  node: GoalNode;
  onToggleComplete: (id: string) => void;
  onToggleExpand: (id: string) => void;
  onDelete: (id: string) => void;
  onAddChild: (parentId: string, title: string, importance: Level, urgency: Level, dueAt: string | null) => void;
  onAddParent: (childId: string, title: string, importance: Level, urgency: Level, dueAt: string | null) => void;
  onSetIndicators: (id: string, importance: Level, urgency: Level) => void;
  onRename: (id: string, title: string) => void;
  onSetDescription: (id: string, description: string) => void;
  onSetDueAt: (id: string, dueAt: string | null) => void;
  onMoveGoal: (sourceGoalId: string, targetGoalId: string, mode: GoalDropMode) => void;
  draggingGoalId: string | null;
  onGoalDragStart: (goalId: string) => void;
  onGoalDragEnd: () => void;
  selectedGoalId: string | null;
  onSelectGoal: (goal: GoalDrag) => void;
}) {
  const [adding, setAdding] = useState(false);
  const [addingParent, setAddingParent] = useState(false);
  const [subTitle, setSubTitle] = useState("");
  const [subImp, setSubImp] = useState<Level | "">(DEFAULT_LEVEL);
  const [subUrg, setSubUrg] = useState<Level | "">(DEFAULT_LEVEL);
  const [subHasDue, setSubHasDue] = useState(false);
  const [subDueAt, setSubDueAt] = useState("");
  const [parentTitle, setParentTitle] = useState("");
  const [parentImp, setParentImp] = useState<Level | "">(DEFAULT_LEVEL);
  const [parentUrg, setParentUrg] = useState<Level | "">(DEFAULT_LEVEL);
  const [parentHasDue, setParentHasDue] = useState(false);
  const [parentDueAt, setParentDueAt] = useState("");
  const [dueAtDraft, setDueAtDraft] = useState(() => toDateInputValue(node.dueAt));
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(node.title);
  const [editingDescription, setEditingDescription] = useState(false);
  const [descriptionDraft, setDescriptionDraft] = useState(node.description);
  const [showDescriptionModal, setShowDescriptionModal] = useState(false);
  const modalDescriptionRef = useRef<HTMLTextAreaElement | null>(null);
  const [siblingDropActive, setSiblingDropActive] = useState(false);
  const [childDropActive, setChildDropActive] = useState(false);
  const nodeTone = severity(node.importance, node.urgency);
  const hasChildren = node.children.length > 0;
  const hasDescription = node.description.trim().length > 0;

  useEffect(() => {
    setDueAtDraft(toDateInputValue(node.dueAt));
  }, [node.dueAt]);

  useEffect(() => {
    setTitleDraft(node.title);
  }, [node.title]);

  useEffect(() => {
    setDescriptionDraft(node.description);
    if (!node.description.trim()) setShowDescriptionModal(false);
  }, [node.description]);

  const canReceiveGoalDrop = (payload: DragPayload | null): payload is GoalDrag =>
    !!payload && payload.kind === "goal" && payload.goalId !== node.id;

  const handleGoalDrop = (event: React.DragEvent<HTMLDivElement>, mode: GoalDropMode) => {
    event.preventDefault();
    event.stopPropagation();
    setSiblingDropActive(false);
    setChildDropActive(false);
    const payload = parseDrag(event.dataTransfer);
    if (!canReceiveGoalDrop(payload)) return;
    onMoveGoal(payload.goalId, node.id, mode);
    onGoalDragEnd();
  };

  const saveTitle = () => {
    const next = titleDraft.trim();
    if (!next) return;
    if (next !== node.title) onRename(node.id, next);
    setEditingTitle(false);
  };

  const saveDescription = () => {
    const next = descriptionDraft.trim();
    if (next !== node.description) onSetDescription(node.id, next);
    setEditingDescription(false);
  };

  return (
    <div className="space-y-1">
      <div
        onDragOver={(event) => {
          const payload = parseDrag(event.dataTransfer);
          if (!canReceiveGoalDrop(payload)) return;
          event.preventDefault();
          event.stopPropagation();
          setSiblingDropActive(true);
          if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
        }}
        onDragLeave={(event) => {
          const rel = event.relatedTarget as Node | null;
          if (rel && event.currentTarget.contains(rel)) return;
          setSiblingDropActive(false);
        }}
        onDrop={(event) => handleGoalDrop(event, "sibling")}
        className={`flex items-start gap-2 rounded-xl border px-2.5 py-2.5 ${
          siblingDropActive ? "border-violet-400/80 bg-violet-500/15" : GOAL_TONE_BG[nodeTone]
        } ${node.completed ? "opacity-70" : ""}`}
      >
        <div
          draggable
          onDragStart={(event) => {
            const payload: GoalDrag = {
              kind: "goal",
              goalId: node.id,
              title: node.title,
              description: node.description,
              importance: node.importance,
              urgency: node.urgency,
            };
            const raw = JSON.stringify(payload);
            if (event.dataTransfer) {
              event.dataTransfer.setData(DRAG_MIME, raw);
              event.dataTransfer.setData("text/plain", raw);
              event.dataTransfer.effectAllowed = "copyMove";
            }
            onGoalDragStart(node.id);
          }}
          onDragEnd={() => {
            onGoalDragEnd();
          }}
          onClick={() => {
            if (node.completed) return;
            onSelectGoal({
              kind: "goal",
              goalId: node.id,
              title: node.title,
              description: node.description,
              importance: node.importance,
              urgency: node.urgency,
            });
          }}
          className={`mt-1 cursor-pointer rounded border p-1 transition ${
            selectedGoalId === node.id
              ? "border-violet-400/70 bg-violet-500/20 text-violet-200"
              : node.completed
              ? "opacity-40 border-slate-700 text-slate-500"
              : "border-transparent text-slate-400 hover:border-slate-600 hover:text-slate-200"
          }`}
          title="Select for scheduler"
        >
          <svg width="12" height="16" viewBox="0 0 12 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden>
            <circle cx="3" cy="2.5" r="1.4" fill="currentColor" />
            <circle cx="9" cy="2.5" r="1.4" fill="currentColor" />
            <circle cx="3" cy="8" r="1.4" fill="currentColor" />
            <circle cx="9" cy="8" r="1.4" fill="currentColor" />
            <circle cx="3" cy="13.5" r="1.4" fill="currentColor" />
            <circle cx="9" cy="13.5" r="1.4" fill="currentColor" />
          </svg>
        </div>

        <div className="min-w-0 flex-1">
          <div className="flex items-start gap-1.5">
            {hasChildren ? (
              <button
                type="button"
                onClick={() => onToggleExpand(node.id)}
                className="mt-0.5 rounded p-1 text-slate-400 hover:bg-slate-800 hover:text-slate-200"
              >
                {node.expanded ? <ChevronDown className="h-4 w-4" /> : <ChevronRight className="h-4 w-4" />}
              </button>
            ) : (
              <span className="w-6" />
            )}

            <button
              type="button"
              onClick={() => onToggleComplete(node.id)}
              className="mt-0.5 rounded-full text-slate-400 hover:text-emerald-300"
            >
              <CheckCircle2 className="h-5 w-5" strokeWidth={node.completed ? 2.6 : 1.8} fill={node.completed ? "rgb(16 185 129)" : "transparent"} />
            </button>

            <div className="min-w-0 flex-1">
              <div className="mb-1 inline-flex items-center gap-1 rounded-full border border-slate-700/80 bg-slate-950/60 px-1.5 py-0.5 text-[9px] uppercase tracking-wide text-slate-300">
                <span className={`h-1.5 w-1.5 rounded-full ${LEVEL_DOT[nodeTone]}`} />
                {LEVEL_LABEL[nodeTone]} Priority
              </div>
              {editingTitle ? (
                <form
                  onSubmit={(event) => {
                    event.preventDefault();
                    saveTitle();
                  }}
                  className="mt-1 space-y-1.5"
                >
                  <input
                    className="w-full rounded-md border border-slate-700 bg-slate-950/80 px-2 py-1.5 text-sm text-slate-100 outline-none focus:border-indigo-400"
                    value={titleDraft}
                    onChange={(event) => setTitleDraft(event.target.value)}
                    autoFocus
                  />
                  <div className="flex items-center gap-1.5">
                    <button
                      type="submit"
                      disabled={!titleDraft.trim()}
                      className={`rounded-md px-2 py-1 text-[10px] ${
                        !titleDraft.trim()
                          ? "bg-slate-700 text-slate-400"
                          : "bg-emerald-500/80 text-white hover:bg-emerald-400"
                      }`}
                    >
                      Save
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setTitleDraft(node.title);
                        setEditingTitle(false);
                      }}
                      className="rounded-md border border-slate-700 px-2 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                    >
                      Cancel
                    </button>
                  </div>
                </form>
              ) : (
                <div className={`text-sm font-medium whitespace-normal break-words leading-snug ${node.completed ? "line-through text-slate-500" : "text-slate-100"}`}>
                  {node.title}
                </div>
              )}
              {node.dueAt && (
                <div className="mt-0.5 text-[10px] text-orange-300">
                  Due: {new Date(node.dueAt).toLocaleString()}
                </div>
              )}
              {editingDescription ? (
                <form
                  onSubmit={(event) => {
                    event.preventDefault();
                    saveDescription();
                  }}
                  className="mt-2 space-y-1.5"
                >
                  <textarea
                    value={descriptionDraft}
                    onChange={(event) => setDescriptionDraft(event.target.value)}
                    rows={4}
                    className="w-full rounded-md border border-slate-700 bg-slate-950/80 px-2 py-1.5 text-[12px] text-slate-100 outline-none focus:border-indigo-400"
                    placeholder="Add more information for this goal..."
                  />
                  <div className="flex items-center gap-1.5">
                    <button
                      type="submit"
                      className="rounded-md bg-emerald-500/80 px-2 py-1 text-[10px] text-white hover:bg-emerald-400"
                    >
                      Save description
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setDescriptionDraft(node.description);
                        setEditingDescription(false);
                      }}
                      className="rounded-md border border-slate-700 px-2 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                    >
                      Cancel
                    </button>
                  </div>
                </form>
              ) : null}

              <div className="mt-1 flex flex-wrap items-center gap-2 text-[10px] text-slate-400">
                <IndicatorSelect
                  label="Imp"
                  value={node.importance}
                  onChange={(value) => onSetIndicators(node.id, ensureLevel(value), node.urgency)}
                />
                <IndicatorSelect
                  label="Urg"
                  value={node.urgency}
                  onChange={(value) => onSetIndicators(node.id, node.importance, ensureLevel(value))}
                />
                <label className="inline-flex items-center gap-1 text-[10px] text-slate-400">
                  <input
                    type="checkbox"
                    checked={!!node.dueAt}
                    onChange={(event) => {
                      if (!event.target.checked) {
                        setDueAtDraft("");
                        onSetDueAt(node.id, null);
                        return;
                      }
                      const fallback = dueAtDraft || toDateInputValue(new Date().toISOString());
                      setDueAtDraft(fallback);
                      onSetDueAt(node.id, fromDateInputValue(fallback));
                    }}
                    className="h-3.5 w-3.5 rounded border-slate-600 bg-slate-900 text-indigo-400"
                  />
                  Due
                </label>
                {!!node.dueAt && (
                  <input
                    type="datetime-local"
                    value={dueAtDraft}
                    onChange={(event) => {
                      const nextValue = event.target.value;
                      setDueAtDraft(nextValue);
                      onSetDueAt(node.id, fromDateInputValue(nextValue));
                    }}
                    className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-[10px] outline-none focus:border-indigo-400"
                  />
                )}
              </div>
              <div className="mt-2 flex flex-wrap items-center gap-1">
                <button
                  type="button"
                  onClick={() => setAdding((value) => !value)}
                  className="rounded-md border border-slate-700 px-1.5 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                >
                  <Plus className="mr-1 inline h-3 w-3" /> Child
                </button>
                <button
                  type="button"
                  onClick={() => setAddingParent((value) => !value)}
                  className="rounded-md border border-slate-700 px-1.5 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                >
                  Parent
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (editingTitle) {
                      setTitleDraft(node.title);
                      setEditingTitle(false);
                      return;
                    }
                    setEditingDescription(false);
                    setEditingTitle(true);
                  }}
                  className="rounded-md border border-slate-700 px-1.5 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                >
                  {editingTitle ? "Close" : "Edit"}
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (editingDescription) {
                      setDescriptionDraft(node.description);
                      setEditingDescription(false);
                      return;
                    }
                    setEditingTitle(false);
                    setEditingDescription(true);
                  }}
                  className="rounded-md border border-slate-700 px-1.5 py-1 text-[10px] text-slate-300 hover:bg-slate-800"
                >
                  {editingDescription ? "Close description" : hasDescription ? "Edit description" : "Add description"}
                </button>
                {hasDescription && (
                  <button
                    type="button"
                    onClick={() => setShowDescriptionModal(true)}
                    className="rounded-md border border-cyan-400/40 bg-cyan-500/10 px-1.5 py-1 text-[10px] text-cyan-100 hover:bg-cyan-500/20"
                  >
                    See more
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => onDelete(node.id)}
                  className="rounded p-1 text-slate-500 hover:bg-slate-800 hover:text-rose-400"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>

      {draggingGoalId && draggingGoalId !== node.id && (
        <div
          onDragOver={(event) => {
            const payload = parseDrag(event.dataTransfer);
            if (!canReceiveGoalDrop(payload)) return;
            event.preventDefault();
            event.stopPropagation();
            setChildDropActive(true);
            if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
          }}
          onDragLeave={(event) => {
            const rel = event.relatedTarget as Node | null;
            if (rel && event.currentTarget.contains(rel)) return;
            setChildDropActive(false);
          }}
          onDrop={(event) => handleGoalDrop(event, "child")}
          className={`ml-7 rounded-lg border border-dashed px-2.5 py-1 text-[10px] ${
            childDropActive
              ? "border-emerald-400/80 bg-emerald-500/15 text-emerald-200"
              : "border-slate-700 text-slate-500"
          }`}
        >
          Drop as child of {node.title}
        </div>
      )}

      <AnimatePresence initial={false}>
        {adding && (
          <motion.form
            initial={{ opacity: 0, y: -4 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -4 }}
            onSubmit={(event) => {
              event.preventDefault();
              if (!subTitle.trim() || !subImp || !subUrg) return;
              onAddChild(node.id, subTitle.trim(), subImp, subUrg, subHasDue ? fromDateInputValue(subDueAt) : null);
              setSubTitle("");
              setSubImp(DEFAULT_LEVEL);
              setSubUrg(DEFAULT_LEVEL);
              setSubHasDue(false);
              setSubDueAt("");
              setAdding(false);
            }}
            className="ml-7 flex flex-wrap items-center gap-2"
          >
            <input
              className="min-w-[180px] flex-1 rounded-lg border border-slate-700 bg-slate-950/80 px-2.5 py-1.5 text-xs outline-none focus:border-indigo-400"
              placeholder="Add child bracket/task"
              value={subTitle}
              onChange={(event) => setSubTitle(event.target.value)}
              autoFocus
            />
            <IndicatorSelect label="Imp" value={subImp} onChange={setSubImp} required />
            <IndicatorSelect label="Urg" value={subUrg} onChange={setSubUrg} required />
            <label className="inline-flex items-center gap-1 text-[10px] text-slate-400">
              <input
                type="checkbox"
                checked={subHasDue}
                onChange={(event) => {
                  setSubHasDue(event.target.checked);
                  if (!event.target.checked) setSubDueAt("");
                }}
                className="h-3.5 w-3.5 rounded border-slate-600 bg-slate-900 text-indigo-400"
              />
              Due
            </label>
            {subHasDue && (
              <input
                type="datetime-local"
                value={subDueAt}
                onChange={(event) => setSubDueAt(event.target.value)}
                className="rounded-lg border border-slate-700 bg-slate-950/80 px-2 py-1 text-[11px] outline-none focus:border-indigo-400"
              />
            )}
            <button
              type="submit"
              disabled={!subTitle.trim() || !subImp || !subUrg || (subHasDue && !subDueAt)}
              className={`rounded-lg px-2.5 py-1.5 text-xs font-medium ${
                !subTitle.trim() || !subImp || !subUrg || (subHasDue && !subDueAt)
                  ? "bg-slate-700 text-slate-400"
                  : "bg-indigo-500 text-white hover:bg-indigo-400"
              }`}
            >
              Add
            </button>
          </motion.form>
        )}
      </AnimatePresence>

      <AnimatePresence initial={false}>
        {addingParent && (
          <motion.form
            initial={{ opacity: 0, y: -4 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -4 }}
            onSubmit={(event) => {
              event.preventDefault();
              if (!parentTitle.trim() || !parentImp || !parentUrg) return;
              onAddParent(
                node.id,
                parentTitle.trim(),
                parentImp,
                parentUrg,
                parentHasDue ? fromDateInputValue(parentDueAt) : null
              );
              setParentTitle("");
              setParentImp(DEFAULT_LEVEL);
              setParentUrg(DEFAULT_LEVEL);
              setParentHasDue(false);
              setParentDueAt("");
              setAddingParent(false);
            }}
            className="ml-7 flex flex-wrap items-center gap-2"
          >
            <input
              className="min-w-[180px] flex-1 rounded-lg border border-slate-700 bg-slate-950/80 px-2.5 py-1.5 text-xs outline-none focus:border-indigo-400"
              placeholder="Add parent above this goal"
              value={parentTitle}
              onChange={(event) => setParentTitle(event.target.value)}
              autoFocus
            />
            <IndicatorSelect label="Imp" value={parentImp} onChange={setParentImp} required />
            <IndicatorSelect label="Urg" value={parentUrg} onChange={setParentUrg} required />
            <label className="inline-flex items-center gap-1 text-[10px] text-slate-400">
              <input
                type="checkbox"
                checked={parentHasDue}
                onChange={(event) => {
                  setParentHasDue(event.target.checked);
                  if (!event.target.checked) setParentDueAt("");
                }}
                className="h-3.5 w-3.5 rounded border-slate-600 bg-slate-900 text-indigo-400"
              />
              Due
            </label>
            {parentHasDue && (
              <input
                type="datetime-local"
                value={parentDueAt}
                onChange={(event) => setParentDueAt(event.target.value)}
                className="rounded-lg border border-slate-700 bg-slate-950/80 px-2 py-1 text-[11px] outline-none focus:border-indigo-400"
              />
            )}
            <button
              type="submit"
              disabled={!parentTitle.trim() || !parentImp || !parentUrg || (parentHasDue && !parentDueAt)}
              className={`rounded-lg px-2.5 py-1.5 text-xs font-medium ${
                !parentTitle.trim() || !parentImp || !parentUrg || (parentHasDue && !parentDueAt)
                  ? "bg-slate-700 text-slate-400"
                  : "bg-indigo-500 text-white hover:bg-indigo-400"
              }`}
            >
              Add parent
            </button>
          </motion.form>
        )}
      </AnimatePresence>

      {node.expanded && hasChildren && (
        <div className="ml-7 border-l border-slate-800 pl-3 space-y-2">
          {sortGoals(node.children).map((child) => (
            <GoalTreeNode
              key={child.id}
              node={child}
              onToggleComplete={onToggleComplete}
              onToggleExpand={onToggleExpand}
              onDelete={onDelete}
              onAddChild={onAddChild}
              onAddParent={onAddParent}
              onSetIndicators={onSetIndicators}
              onRename={onRename}
              onSetDescription={onSetDescription}
              onSetDueAt={onSetDueAt}
              onMoveGoal={onMoveGoal}
              draggingGoalId={draggingGoalId}
              onGoalDragStart={onGoalDragStart}
              onGoalDragEnd={onGoalDragEnd}
              selectedGoalId={selectedGoalId}
              onSelectGoal={onSelectGoal}
            />
          ))}
        </div>
      )}

      <AnimatePresence>
        {showDescriptionModal && hasDescription && (
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/80 p-4"
            onClick={() => setShowDescriptionModal(false)}
          >
            <motion.div
              initial={{ opacity: 0, y: 10, scale: 0.98 }}
              animate={{ opacity: 1, y: 0, scale: 1 }}
              exit={{ opacity: 0, y: 10, scale: 0.98 }}
              transition={{ type: "spring", stiffness: 260, damping: 24 }}
              onClick={(event) => event.stopPropagation()}
              className="w-full max-w-lg rounded-2xl border border-slate-700 bg-slate-900 p-4 md:p-5"
            >
              <div className="flex items-start justify-between gap-2">
                <h3 className="text-base font-semibold text-slate-100">{node.title}</h3>
                <button
                  type="button"
                  onClick={() => setShowDescriptionModal(false)}
                  className="rounded-md border border-slate-700 p-1 text-slate-300 hover:bg-slate-800"
                  aria-label="Close description"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
              <div className="mt-3 space-y-2">
                <textarea
                  ref={modalDescriptionRef}
                  value={descriptionDraft}
                  onChange={(event) => setDescriptionDraft(event.target.value)}
                  rows={10}
                  className="w-full max-h-[60vh] rounded-xl border border-slate-700 bg-slate-950/70 px-3 py-2 text-sm text-slate-200 outline-none focus:border-indigo-400 custom-scroll"
                />
                <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-400">
                  <span>Select text to highlight and copy.</span>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => {
                        modalDescriptionRef.current?.focus();
                        modalDescriptionRef.current?.select();
                      }}
                      className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      Select all
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        void navigator.clipboard.writeText(descriptionDraft).catch(() => {});
                      }}
                      className="rounded-md border border-slate-700 bg-slate-900 px-2 py-1 text-slate-300 hover:bg-slate-800"
                    >
                      Copy
                    </button>
                  </div>
                </div>
              </div>
              <div className="mt-4 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => saveDescription()}
                  disabled={descriptionDraft.trim() === node.description}
                  className={`rounded-lg px-3 py-1.5 text-sm ${
                    descriptionDraft.trim() === node.description
                      ? "border border-slate-700 bg-slate-900 text-slate-500"
                      : "bg-emerald-500/80 text-white hover:bg-emerald-400"
                  }`}
                >
                  Save changes
                </button>
                <button
                  type="button"
                  onClick={() => setShowDescriptionModal(false)}
                  className="rounded-lg border border-slate-700 bg-slate-900 px-3 py-1.5 text-sm text-slate-300 hover:bg-slate-800"
                >
                  Close
                </button>
              </div>
            </motion.div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

function StatsPanel({
  stats,
  recurringRate,
  oneOffRate,
}: {
  stats: {
    goalTotal: number;
    goalDone: number;
    oneOffTotal: number;
    oneOffDone: number;
    weeklyOneOffTotal: number;
    weeklyOneOffDone: number;
    weeklyRecurringTotal: number;
    weeklyRecurringDone: number;
    streak: number;
    perfectDays: number;
    pendingGoals: Array<GoalNode & { depth: number }>;
    pendingOneOff: OneOffTask[];
    pendingRecurringToday: RecurringTask[];
    urgentDeadlines: Array<{
      id: string;
      title: string;
      dueAt: string;
      remainingMs: number;
      elapsedRatio: number;
    }>;
  };
  recurringRate: number;
  oneOffRate: number;
}) {
  return (
    <div className="mt-5 space-y-4">
      <div className="grid grid-cols-1 gap-3 md:grid-cols-4">
        <StatCard
          title="Goal Progress"
          value={`${stats.goalDone}/${stats.goalTotal}`}
          subtitle={`${stats.goalTotal ? Math.round((stats.goalDone / stats.goalTotal) * 100) : 0}% complete`}
        />
        <StatCard
          title="Weekly One-off"
          value={`${stats.weeklyOneOffDone}/${stats.weeklyOneOffTotal}`}
          subtitle={`${oneOffRate}% complete this week`}
        />
        <StatCard
          title="Weekly Recurring"
          value={`${stats.weeklyRecurringDone}/${stats.weeklyRecurringTotal}`}
          subtitle={`${recurringRate}% complete this week`}
        />
        <StatCard title="Current Streak" value={`${stats.streak}`} subtitle={`${stats.perfectDays} perfect days total`} />
      </div>

      <div className="grid grid-cols-1 gap-3 lg:grid-cols-4">
        <section className="rounded-2xl border border-slate-800 bg-slate-900/70 p-4">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Urgent Deadlines</h3>
          <div className="mt-3 max-h-[340px] space-y-2 overflow-auto custom-scroll">
            {stats.urgentDeadlines.length === 0 ? (
              <p className="text-sm text-emerald-300">No active goal deadlines.</p>
            ) : (
              stats.urgentDeadlines.map((goal) => {
                const hue = Math.round(120 - 120 * goal.elapsedRatio);
                const tone = `hsl(${hue} 85% 56%)`;
                const toneBg = `hsla(${hue}, 85%, 56%, 0.14)`;
                const toneBorder = `hsla(${hue}, 85%, 56%, 0.55)`;
                return (
                  <div
                    key={goal.id}
                    className="rounded-lg border px-3 py-2 text-sm"
                    style={{ borderColor: toneBorder, backgroundColor: toneBg }}
                  >
                    <div className="truncate font-medium text-slate-100">{goal.title}</div>
                    <div className="mt-1 text-[11px] text-slate-200/90">{formatTimeRemaining(goal.remainingMs)}</div>
                    <div className="text-[11px] text-slate-300/80">Due: {new Date(goal.dueAt).toLocaleString()}</div>
                    <div className="mt-2 h-1.5 rounded-full bg-slate-800/80">
                      <div
                        className="h-1.5 rounded-full transition-all"
                        style={{ width: `${Math.max(4, goal.elapsedRatio * 100)}%`, backgroundColor: tone }}
                      />
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </section>

        <section className="rounded-2xl border border-slate-800 bg-slate-900/70 p-4">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Unfinished Goals</h3>
          <div className="mt-3 max-h-[340px] space-y-2 overflow-auto custom-scroll">
            {stats.pendingGoals.length === 0 ? (
              <p className="text-sm text-emerald-300">All goals complete.</p>
            ) : (
              stats.pendingGoals.map((goal) => (
                <div key={goal.id} className="rounded-lg border border-slate-700 bg-slate-950/60 px-3 py-2 text-sm">
                  <div className="truncate text-slate-100" style={{ paddingLeft: `${goal.depth * 10}px` }}>
                    {goal.title}
                  </div>
                  <div className="mt-1 text-[11px] text-slate-500">
                    {LEVEL_LABEL[goal.importance]} importance | {LEVEL_LABEL[goal.urgency]} urgency
                  </div>
                </div>
              ))
            )}
          </div>
        </section>

        <section className="rounded-2xl border border-slate-800 bg-slate-900/70 p-4">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Pending One-off Tasks</h3>
          <div className="mt-3 max-h-[340px] space-y-2 overflow-auto custom-scroll">
            {stats.pendingOneOff.length === 0 ? (
              <p className="text-sm text-emerald-300">No pending one-off tasks.</p>
            ) : (
              stats.pendingOneOff.map((task) => (
                <div key={task.id} className="rounded-lg border border-slate-700 bg-slate-950/60 px-3 py-2 text-sm">
                  <div className="truncate text-slate-100">{task.title}</div>
                  <div className="mt-1 text-[11px] text-slate-500">
                    {task.dateKey} at {formatTimeLabel(task.time)}
                  </div>
                </div>
              ))
            )}
          </div>
        </section>

        <section className="rounded-2xl border border-slate-800 bg-slate-900/70 p-4">
          <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-300">Recurring To Do Today</h3>
          <div className="mt-3 max-h-[340px] space-y-2 overflow-auto custom-scroll">
            {stats.pendingRecurringToday.length === 0 ? (
              <p className="text-sm text-emerald-300">All recurring tasks done for today.</p>
            ) : (
              stats.pendingRecurringToday.map((task) => (
                <div key={task.id} className="rounded-lg border border-slate-700 bg-slate-950/60 px-3 py-2 text-sm">
                  <div className="truncate text-slate-100">{task.title}</div>
                  <div className="mt-1 text-[11px] text-slate-500">{formatTimeLabel(task.time)}</div>
                </div>
              ))
            )}
          </div>
        </section>
      </div>
    </div>
  );
}

function StatCard({ title, value, subtitle }: { title: string; value: string; subtitle: string }) {
  return (
    <section className="rounded-2xl border border-slate-800 bg-slate-900/70 p-4">
      <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-400">{title}</h3>
      <div className="mt-2 text-2xl font-semibold text-slate-100">{value}</div>
      <div className="mt-1 text-xs text-slate-500">{subtitle}</div>
    </section>
  );
}

function IndicatorSelect({
  label,
  value,
  onChange,
  required,
}: {
  label: string;
  value: Level | "";
  onChange: (value: Level | "") => void;
  required?: boolean;
}) {
  return (
    <label className="inline-flex items-center gap-1.5">
      <span className="text-[10px] uppercase tracking-wide text-slate-400">{label}</span>
      <select
        value={value}
        onChange={(event) => onChange(event.target.value as Level | "")}
        className="rounded-lg border border-slate-700 bg-slate-950/80 px-2 py-1 text-[11px] text-slate-200 outline-none focus:border-indigo-400"
      >
        {required ? <option value="">Select</option> : null}
        <option value="high">High</option>
        <option value="medium">Medium</option>
        <option value="low">Low</option>
      </select>
    </label>
  );
}
