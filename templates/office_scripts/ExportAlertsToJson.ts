/**
 * ExportAlertsToJson.ts — Production Office Script (Excel on the Web + Power Automate)
 * Reads overdue / actionable alert rows from an `Alerts` worksheet or `tbl_AR` / `tblAlerts` table
 * and returns a strictly typed JSON payload ready for Teams, Outlook, or Slack cloud flows.
 *
 * Zero hardcoded secrets, zero outbound fetch() calls (Power Automate handles HTTP/delivery).
 * Save inside SharePoint / Excel > Automate > Code Editor (or copy into an `.osts` script).
 *
 * Expected table columns (case-insensitive, flexible aliases supported):
 *   - ID / Invoice / Ref / AlertID        (string)
 *   - Party / Customer / Account / Item   (string)
 *   - DueDate / ExpiryDate / Date         (Excel serial number or ISO YYYY-MM-DD)
 *   - Amount / Balance / Value            (numeric, optional)
 *   - Status / Severity / Priority        (string, optional — e.g. OVERDUE, CRITICAL, PAID, CLOSED)
 *   - Owner / Email / Assignee            (string, optional)
 */

interface AlertRecord {
  id: string;
  party: string;
  dueDateIso: string;
  daysOverdue: number;
  amount: number;
  status: string;
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  owner: string;
  sourceTable: string;
  sourceRow: number;
}

interface ExportAlertsPayload {
  schemaVersion: "1.0";
  generatedAtUtc: string;
  workbookName: string;
  sourceUsed: string;
  asOfDateIso: string;
  scannedRows: number;
  alertCount: number;
  totalOverdueAmount: number;
  countsBySeverity: {
    CRITICAL: number;
    HIGH: number;
    MEDIUM: number;
    INFO: number;
  };
  truncated: boolean;
  alerts: AlertRecord[];
  markdownSummary: string;
}

type CellValue = string | number | boolean;

function normalizeHeader(value: CellValue): string {
  return String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
}

function findColumnIndex(headers: string[], aliases: string[]): number {
  for (const alias of aliases) {
    const idx = headers.indexOf(alias);
    if (idx >= 0) {
      return idx;
    }
  }
  return -1;
}

function excelSerialToIso(value: CellValue): string {
  if (typeof value === "number" && Number.isFinite(value) && value > 20000 && value < 80000) {
    const utcMs = Math.round((value - 25569) * 86400 * 1000);
    return new Date(utcMs).toISOString().slice(0, 10);
  }
  const raw = String(value ?? "").trim();
  const isoMatch = raw.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoMatch) {
    return isoMatch[1];
  }
  return "";
}

function diffDaysIso(asOfIso: string, dueIso: string): number {
  if (!dueIso) {
    return 0;
  }
  const asOfMs = Date.parse(`${asOfIso}T00:00:00Z`);
  const dueMs = Date.parse(`${dueIso}T00:00:00Z`);
  if (Number.isNaN(asOfMs) || Number.isNaN(dueMs)) {
    return 0;
  }
  return Math.floor((asOfMs - dueMs) / 86400000);
}

function parseNumeric(value: CellValue): number {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }
  const cleaned = String(value ?? "").replace(/[,$\s\u200e\u200f]/g, "");
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function classifySeverity(daysOverdue: number, rawStatus: string): "CRITICAL" | "HIGH" | "MEDIUM" | "INFO" {
  const st = rawStatus.toUpperCase();
  if (st.includes("CRITICAL") || st.includes("EXPIRED") || st.includes("BLOCK") || daysOverdue >= 30) {
    return "CRITICAL";
  }
  if (st.includes("OVERDUE") || st.includes("HIGH") || st.includes("REORDER") || daysOverdue >= 7) {
    return "HIGH";
  }
  if (st.includes("WARN") || st.includes("LOW") || st.includes("DUE") || daysOverdue > 0) {
    return "MEDIUM";
  }
  return "INFO";
}

function isClosedStatus(rawStatus: string): boolean {
  const st = rawStatus.trim().toUpperCase();
  return (
    st === "PAID" ||
    st === "CLOSED" ||
    st === "DONE" ||
    st === "COMPLETED" ||
    st === "RESOLVED" ||
    st === "CANCELLED" ||
    st === "CANCELED" ||
    st === "OK"
  );
}

function buildMarkdownSummary(payload: Omit<ExportAlertsPayload, "markdownSummary">): string {
  if (payload.alertCount === 0) {
    return `No overdue alerts as of ${payload.asOfDateIso} (${payload.scannedRows} rows checked in ${payload.sourceUsed}).`;
  }
  const lines: string[] = [
    `**Overdue Alerts (${payload.alertCount})** — ${payload.workbookName} (${payload.asOfDateIso})`,
    `Total Amount: ${payload.totalOverdueAmount.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`,
    `Severity: CRITICAL ${payload.countsBySeverity.CRITICAL} | HIGH ${payload.countsBySeverity.HIGH} | MEDIUM ${payload.countsBySeverity.MEDIUM} | INFO ${payload.countsBySeverity.INFO}`,
    "",
  ];
  const top = payload.alerts.slice(0, 10);
  for (const a of top) {
    const dueLabel = a.dueDateIso || "n/a";
    lines.push(`- [${a.severity}] ${a.id} — ${a.party} | Due ${dueLabel} (${a.daysOverdue}d) | ${a.amount.toFixed(2)}`);
  }
  if (payload.alertCount > top.length) {
    lines.push(`- ...and ${payload.alertCount - top.length} more item(s).`);
  }
  if (payload.truncated) {
    lines.push(`- _Note: payload capped at ${payload.alerts.length} alerts to stay under Power Automate size limits._`);
  }
  return lines.join("\n");
}

function resolveDataSource(
  workbook: ExcelScript.Workbook,
  preferredSource: string
): { name: string; values: CellValue[][] } {
  const tableCandidates = [preferredSource, "tbl_AR", "tblAlerts", "tbl_Alerts"].filter((s) => s.length > 0);
  for (const tblName of tableCandidates) {
    const tbl = workbook.getTable(tblName);
    if (tbl) {
      const vals = tbl.getRange().getValues();
      return { name: `Table:${tbl.getName()}`, values: vals };
    }
  }

  const sheetCandidates = [preferredSource, "Alerts", "AR_Aging", "Overdue"].filter((s) => s.length > 0);
  for (const wsName of sheetCandidates) {
    const ws = workbook.getWorksheet(wsName);
    if (ws) {
      const used = ws.getUsedRange();
      if (used) {
        return { name: `Sheet:${ws.getName()}`, values: used.getValues() };
      }
    }
  }

  throw new Error(
    "No alert source found. Expected table 'tbl_AR' / 'tblAlerts' or worksheet 'Alerts' with header row."
  );
}

function main(
  workbook: ExcelScript.Workbook,
  preferredSource: string = "tbl_AR",
  asOfDateOverrideIso: string = "",
  maxAlerts: number = 100
): ExportAlertsPayload {
  const nowIso = new Date().toISOString();
  const asOfDateIso = /^\d{4}-\d{2}-\d{2}$/.test(asOfDateOverrideIso.trim())
    ? asOfDateOverrideIso.trim()
    : nowIso.slice(0, 10);
  const safeMax = Math.max(1, Math.min(500, Math.floor(maxAlerts || 100)));

  const source = resolveDataSource(workbook, preferredSource.trim());
  const rawRows = source.values;
  if (rawRows.length < 2) {
    const emptyBase: Omit<ExportAlertsPayload, "markdownSummary"> = {
      schemaVersion: "1.0",
      generatedAtUtc: nowIso,
      workbookName: workbook.getName(),
      sourceUsed: source.name,
      asOfDateIso,
      scannedRows: 0,
      alertCount: 0,
      totalOverdueAmount: 0,
      countsBySeverity: { CRITICAL: 0, HIGH: 0, MEDIUM: 0, INFO: 0 },
      truncated: false,
      alerts: [],
    };
    return { ...emptyBase, markdownSummary: buildMarkdownSummary(emptyBase) };
  }

  const headers = rawRows[0].map(normalizeHeader);
  const colId = findColumnIndex(headers, ["id", "alertid", "invoice", "invoiceno", "invno", "ref", "reference", "sku", "code"]);
  const colParty = findColumnIndex(headers, ["party", "customer", "client", "vendor", "account", "item", "description", "name"]);
  const colDue = findColumnIndex(headers, ["duedate", "due", "expirydate", "expiry", "date", "targetdate"]);
  const colAmt = findColumnIndex(headers, ["balance", "amount", "overdueamount", "total", "value", "dueamount"]);
  const colStatus = findColumnIndex(headers, ["status", "severity", "priority", "alerttype", "state"]);
  const colOwner = findColumnIndex(headers, ["owner", "email", "assignee", "responsible", "user"]);

  const matched: AlertRecord[] = [];
  const counts = { CRITICAL: 0, HIGH: 0, MEDIUM: 0, INFO: 0 };
  let totalAmt = 0;

  for (let i = 1; i < rawRows.length; i++) {
    const row = rawRows[i];
    const statusText = colStatus >= 0 ? String(row[colStatus] ?? "").trim() : "";
    if (isClosedStatus(statusText)) {
      continue;
    }

    const dueIso = colDue >= 0 ? excelSerialToIso(row[colDue]) : "";
    const daysOverdue = diffDaysIso(asOfDateIso, dueIso);
    const flaggedByStatus = /OVERDUE|EXPIRED|CRITICAL|HIGH|REORDER|ALERT|WARN|LOW|DUE/.test(
      statusText.toUpperCase()
    );
    if (daysOverdue <= 0 && !flaggedByStatus) {
      continue;
    }

    const amount = colAmt >= 0 ? parseNumeric(row[colAmt]) : 0;
    const severity = classifySeverity(daysOverdue, statusText);
    const record: AlertRecord = {
      id: colId >= 0 ? String(row[colId] ?? `ROW-${i + 1}`).trim() : `ROW-${i + 1}`,
      party: colParty >= 0 ? String(row[colParty] ?? "").trim() : "",
      dueDateIso: dueIso,
      daysOverdue: Math.max(0, daysOverdue),
      amount: Math.round(amount * 100) / 100,
      status: statusText || (daysOverdue > 0 ? "OVERDUE" : "ALERT"),
      severity,
      owner: colOwner >= 0 ? String(row[colOwner] ?? "").trim() : "",
      sourceTable: source.name,
      sourceRow: i + 1,
    };

    matched.push(record);
    counts[severity] += 1;
    totalAmt += record.amount;
  }

  // Sort most urgent first: severity rank -> days overdue desc -> amount desc
  const sevRank: Record<AlertRecord["severity"], number> = {
    CRITICAL: 0,
    HIGH: 1,
    MEDIUM: 2,
    INFO: 3,
  };
  matched.sort((a, b) => {
    if (sevRank[a.severity] !== sevRank[b.severity]) {
      return sevRank[a.severity] - sevRank[b.severity];
    }
    if (b.daysOverdue !== a.daysOverdue) {
      return b.daysOverdue - a.daysOverdue;
    }
    return b.amount - a.amount;
  });

  const truncated = matched.length > safeMax;
  const alerts = matched.slice(0, safeMax);

  const base: Omit<ExportAlertsPayload, "markdownSummary"> = {
    schemaVersion: "1.0",
    generatedAtUtc: nowIso,
    workbookName: workbook.getName(),
    sourceUsed: source.name,
    asOfDateIso,
    scannedRows: rawRows.length - 1,
    alertCount: matched.length,
    totalOverdueAmount: Math.round(totalAmt * 100) / 100,
    countsBySeverity: counts,
    truncated,
    alerts,
  };

  return {
    ...base,
    markdownSummary: buildMarkdownSummary(base),
  };
}
