import { daysBetween } from "./duration.ts";
import { roomLabel } from "./history.ts";
import { workOrderKey } from "./wo-ledger.ts";
import type { WorkOrder, WorkOrderSourceRow } from "./types.ts";

export const REPEAT_WINDOW_DAYS = 30;

export type RepeatRow = {
  key: string;
  room: string;
  item: string;
  issue: string;
  reportedDay: string;
  completedDay: string | null;
  completedBy: string;
};

export type RepeatFlag = {
  days: number;
  priorDay: string;
  priorBy: string;
  room: string;
  item: string;
  issue: string;
};

/** "Issue" is Quore's blank placeholder. A real issue, such as Drywall, stays distinct. */
export function repeatIssue(issue: string | null | undefined): string {
  const value = (issue ?? "").trim().toLowerCase();
  if (!value || value === "issue" || value === "n/a" || value === "na" || value === "-" || value === "—") return "";
  return value;
}

export function repeatJobKey(room: string, item: string, issue: string): string {
  return `${roomLabel(room).toLowerCase()}|${item.trim().toLowerCase()}|${repeatIssue(issue)}`;
}

export function repeatRowFromSource(row: WorkOrderSourceRow): RepeatRow | null {
  const reportedDay = (row.reportedAt ?? "").slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(reportedDay)) return null;
  const completedDay = (row.completedAt ?? "").slice(0, 10);
  return {
    key: workOrderKey(row),
    room: roomLabel(row.area),
    item: row.itemType || "",
    issue: row.issueType || "",
    reportedDay,
    completedDay: /^\d{4}-\d{2}-\d{2}$/.test(completedDay) ? completedDay : null,
    completedBy: row.completedBy || "",
  };
}

export function repeatRowFromWorkOrder(row: WorkOrder): RepeatRow | null {
  const reportedDay = (row.reportedAt ?? "").slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(reportedDay)) return null;
  const completedDay = (row.completedAt ?? "").slice(0, 10);
  return {
    key: workOrderKey({
      hotel: row.hotel,
      status: row.status,
      area: row.area,
      itemType: row.itemType,
      issueType: row.issueType,
      reportedAt: row.reportedAt,
      description: row.description,
      reportedBy: row.reportedBy,
      requestedBy: row.requestedBy,
      assignedTo: row.assignedTo,
      dueDate: row.dueDate,
      responseTime: row.responseTime,
      workLoad: row.workLoad,
      completedAt: row.completedAt,
      completedBy: row.completedBy,
      resolution: row.resolution,
      cost: row.cost,
      notes: row.notes,
    }),
    room: roomLabel(row.area),
    item: row.itemType || "",
    issue: row.issueType || "",
    reportedDay,
    completedDay: /^\d{4}-\d{2}-\d{2}$/.test(completedDay) ? completedDay : null,
    completedBy: row.completedBy || "",
  };
}

function earlierClose(prior: RepeatRow, current: RepeatRow): boolean {
  if (!prior.completedDay) return false;
  if (prior.completedDay < current.reportedDay) return true;
  if (prior.completedDay > current.reportedDay) return false;
  return prior.reportedDay < current.reportedDay;
}

/** Later request in the same room, for the same item, after a completion inside 30 days. */
export function repeatFlags(current: RepeatRow[], history: RepeatRow[] = []): Map<string, RepeatFlag> {
  const pool = new Map<string, RepeatRow>();
  for (const row of [...history, ...current]) pool.set(row.key, row);
  const groups = new Map<string, RepeatRow[]>();
  for (const row of pool.values()) {
    const key = repeatJobKey(row.room, row.item, row.issue);
    const list = groups.get(key) ?? [];
    list.push(row);
    groups.set(key, list);
  }
  const flags = new Map<string, RepeatFlag>();
  for (const row of current) {
    const group = groups.get(repeatJobKey(row.room, row.item, row.issue)) ?? [];
    let best: RepeatRow | null = null;
    for (const prior of group) {
      if (prior.key === row.key || !earlierClose(prior, row)) continue;
      const days = daysBetween(prior.completedDay, row.reportedDay);
      if (days == null || days < 0 || days > REPEAT_WINDOW_DAYS) continue;
      if (!best || (prior.completedDay ?? "") > (best.completedDay ?? "")) best = prior;
    }
    if (!best?.completedDay) continue;
    const days = daysBetween(best.completedDay, row.reportedDay);
    if (days == null) continue;
    flags.set(row.key, {
      days,
      priorDay: best.completedDay,
      priorBy: best.completedBy,
      room: roomLabel(row.room),
      item: row.item,
      issue: repeatIssue(row.issue),
    });
  }
  return flags;
}
