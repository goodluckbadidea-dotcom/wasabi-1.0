import React, { useState, useRef, useEffect, useCallback, useMemo } from "react";
import { buildSystemPrompt } from "./system-prompt.js";
import { fetchAgentConfig, buildDynamicPrompt, seedAgentConfig, invalidateAgentConfig } from "./agent-config.js";
// SYSTEM is now section-aware — resolved per-call in runAgent

// ─── FILE PARSING LIBS (loaded lazily) ───────────────────────────────────────
async function loadXLSX() {
  if (window._XLSX) return window._XLSX;
  await new Promise((res, rej) => {
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = res; s.onerror = rej;
    document.head.appendChild(s);
  });
  window._XLSX = window.XLSX;
  return window.XLSX;
}
async function loadMammoth() {
  if (window._mammoth) return window._mammoth;
  await new Promise((res, rej) => {
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js";
    s.onload = res; s.onerror = rej;
    document.head.appendChild(s);
  });
  window._mammoth = window.mammoth;
  return window.mammoth;
}

// Returns { type: "pdf", base64, name } | { type: "text", text, name } | { error }
async function parseAttachment(file) {
  const name = file.name;
  const ext = name.split(".").pop().toLowerCase();

  if (ext === "pdf") {
    return new Promise((res) => {
      const reader = new FileReader();
      reader.onload = e => {
        const base64 = e.target.result.split(",")[1];
        res({ type: "pdf", base64, name });
      };
      reader.onerror = () => res({ error: "Could not read PDF" });
      reader.readAsDataURL(file);
    });
  }

  if (["txt", "csv", "tsv", "md", "json"].includes(ext)) {
    return new Promise((res) => {
      const reader = new FileReader();
      reader.onload = e => res({ type: "text", text: e.target.result, name });
      reader.onerror = () => res({ error: "Could not read file" });
      reader.readAsText(file);
    });
  }

  if (["xlsx", "xls", "xlsm"].includes(ext)) {
    try {
      const XLSX = await loadXLSX();
      return new Promise((res) => {
        const reader = new FileReader();
        reader.onload = e => {
          try {
            const wb = XLSX.read(e.target.result, { type: "array" });
            const sheets = wb.SheetNames.map(sn => {
              const csv = XLSX.utils.sheet_to_csv(wb.Sheets[sn]);
              return "=== Sheet: " + sn + " ===\n" + csv;
            }).join("\n\n");
            res({ type: "text", text: sheets, name });
          } catch (err) {
            res({ error: `Excel parse error: ${err.message}` });
          }
        };
        reader.onerror = () => res({ error: "Could not read Excel file" });
        reader.readAsArrayBuffer(file);
      });
    } catch { return { error: "Could not load Excel parser" }; }
  }

  if (["docx", "doc"].includes(ext)) {
    try {
      const mammoth = await loadMammoth();
      return new Promise((res) => {
        const reader = new FileReader();
        reader.onload = async e => {
          try {
            const result = await mammoth.extractRawText({ arrayBuffer: e.target.result });
            res({ type: "text", text: result.value, name });
          } catch (err) {
            res({ error: `Word parse error: ${err.message}` });
          }
        };
        reader.onerror = () => res({ error: "Could not read Word file" });
        reader.readAsArrayBuffer(file);
      });
    } catch { return { error: "Could not load Word parser" }; }
  }

  return { error: `Unsupported file type: .${ext}` };
}

// ─── CONFIGURATION ────────────────────────────────────────────────────────────
const WORKER_URL = "https://cowork-notion-pm.goodluckbadidea.workers.dev";
const ANTHROPIC_API = `${WORKER_URL}/claude`;
const MODEL = "claude-sonnet-4-20250514";

// logCache: uses DB.notifications with Type="log-entry" — no separate DB needed
const DB = {
  projects:      "10c8930b23b445338d6983f6b8690347",
  skus:          "9a0462fc493a4c66881c8355e250d4d3",
  vendors:       "c56adb9c25ee4d939132d1681edf3213",
  rules:         "f673edbdb8274937a9b51775e36eee35",
  changelog:     "d44e22c6873e415dbb2a5657e132c627",
  notifications: "93b1b334cdcd4de498cc6c7ef09dd920",
  agentConfig:   "b0bd8422027a460ab56f8839caa705a1",
  queue:         "dc1ce37253814fa0a472a457736a6286",
  lineItems:     "cb94808287854061a8605d6126692f68",
};

const PRESET_PROMPTS = [
  { label: "TODAY'S SUMMARY", prompt: "Give me a summary of today's production activity — any projects that need attention, upcoming deadlines, and current statuses." },
  { label: "THIS WEEK'S SUMMARY", prompt: "Give me a summary of this week — what's in progress, what's due soon, and anything that needs follow-up." },
  { label: "THIS MONTH AT A GLANCE", prompt: "Give me a high-level overview of this month — project pipeline, vendor activity, shipping timelines, and any flags." },
  { label: "VISUALIZE PROJECTS", visualize: true },
  { label: "VISUALIZE LAST 30 DAYS", visualizeMonth: true },
  { label: "VISUALIZE NEXT 30 DAYS", visualizeTwoWeeks: true },
];

// Actions available in the Coordinator FAB menu

// ─── TE STATUS COLORS ─────────────────────────────────────────────────────────
const STATUS_COLORS = {
  "Design":              "#FF4800",   // orange
  "Waiting on Deposit":  "#FF8C42",   // orange-mid
  "Waiting on Vendor":   "#FFB347",   // orange-light
  "Awaiting PO":         "#FFC97A",   // orange-pale
  "In Production":       "#7DC143",   // wasabi green
  "Quality Check":       "#9DD467",   // wasabi light
  "Shipping":            "#2A6B38",   // deep green
  "Delivered":           "#7DC143",   // wasabi
  "Cancelled":           "#9A8E82",   // muted
};
const FALLBACK_COLORS = ["#8B7355","#A0926E","#B5A882","#C9BD96","#6B5E4A","#7A6D58","#89806B"];

// ─── MONDAY.COM INTEGRATION ──────────────────────────────────────────────────
const MONDAY_BOARDS = {
  projects: [
    { id: "18197307451", label: "Product" },
    { id: "18197306341", label: "Growth/Awareness" },
    { id: "18197304272", label: "Website" },
    { id: "18017352295", label: "In-Store" },
    { id: "18313047451", label: "Comms/Engagement" },
  ],
  intake: { id: "18004289904", label: "Intake Hub" },
};
const MONDAY_ALL_IDS = [...MONDAY_BOARDS.projects.map(b => b.id), MONDAY_BOARDS.intake.id];
const MONDAY_BOARD_LABELS = {};
MONDAY_BOARDS.projects.forEach(b => { MONDAY_BOARD_LABELS[b.id] = b.label; });
MONDAY_BOARD_LABELS[MONDAY_BOARDS.intake.id] = MONDAY_BOARDS.intake.label;

const BOARD_COLORS = {
  "Product":           "#5B6ABF",
  "Growth/Awareness":  "#8B5CF6",
  "Website":           "#3B82F6",
  "In-Store":          "#06B6D4",
  "Comms/Engagement":  "#EC4899",
  "Intake Hub":        "#F59E0B",
};

const MONDAY_STATUS_COLORS = {
  "Working on it":     "#FDAB3D",
  "Done":              "#00C875",
  "Stuck":             "#E2445C",
  "Waiting on Vendor": "#FDAB3D",
  "Not Started":       "#C4C4C4",
  "Default":           "#C4C4C4",
  "Approved":          "#00C875",
  "Pending":           "#FDAB3D",
  "Rejected":          "#E2445C",
};

const MONDAY_PRIORITY_COLORS = {
  "🚨 Critical": "#E2445C",
  "🚨 High":     "#E2445C",
  "🔥 Medium":   "#FDAB3D",
  "⬜ Low":      "#579BFC",
  "Critical":    "#E2445C",
  "High":        "#E2445C",
  "Medium":      "#FDAB3D",
  "Low":         "#579BFC",
};

function normalizeMondayData(boards) {
  const rows = [];
  boards.forEach(board => {
    const isIntake = board.id === MONDAY_BOARDS.intake.id;
    const boardLabel = MONDAY_BOARD_LABELS[board.id] || board.name;
    // Build column title→id map
    const colMap = {};
    (board.columns || []).forEach(c => { colMap[c.title.toLowerCase().trim()] = c.id; });
    // Helper: get column text by title keyword
    const getCol = (item, ...keywords) => {
      for (const kw of keywords) {
        const kwl = kw.toLowerCase();
        const key = Object.keys(colMap).find(k => k.includes(kwl));
        if (key) {
          const cv = item.column_values.find(v => v.id === colMap[key]);
          if (cv && cv.text) return cv.text;
        }
      }
      return "";
    };
    (board.items_page?.items || []).forEach(item => {
      if (isIntake) {
        rows.push({
          id: item.id, board: boardLabel, isIntake: true,
          name: item.name, group: item.group?.title || "",
          projectType: getCol(item, "project type"),
          requestedBy: getCol(item, "requested by"),
          approvalStatus: getCol(item, "approval status"),
          targetDeadline: getCol(item, "target deadline"),
          description: getCol(item, "description", "notes"),
          updatedAt: item.updated_at,
        });
      } else {
        rows.push({
          id: item.id, board: boardLabel, isIntake: false,
          name: item.name, group: item.group?.title || "",
          projectStatus: getCol(item, "project status"),
          involvedTeam: getCol(item, "involved team"),
          assignedPM: getCol(item, "assigned pm"),
          assignedDesign: getCol(item, "assigned design"),
          nextSteps: getCol(item, "next steps"),
          priority: getCol(item, "priority"),
          goLiveDate: getCol(item, "go live date"),
          updatedAt: item.updated_at,
        });
      }
    });
  });
  return rows;
}

// ─── PIE CHART COMPONENT ──────────────────────────────────────────────────────
function PieChart({ chartData: data, total }) {
  const SIZE = 180;
  const CX = SIZE / 2, CY = SIZE / 2, R = 72, INNER = 40;
  const [hov, setHov] = React.useState(null);

  let cumAngle = -Math.PI / 2;
  const slices = data.map((d, i) => {
    const angle = (d.count / total) * 2 * Math.PI;
    const startAngle = cumAngle;
    cumAngle += angle;
    const endAngle = cumAngle;
    const x1 = CX + R * Math.cos(startAngle);
    const y1 = CY + R * Math.sin(startAngle);
    const x2 = CX + R * Math.cos(endAngle);
    const y2 = CY + R * Math.sin(endAngle);
    const xi1 = CX + INNER * Math.cos(startAngle);
    const yi1 = CY + INNER * Math.sin(startAngle);
    const xi2 = CX + INNER * Math.cos(endAngle);
    const yi2 = CY + INNER * Math.sin(endAngle);
    const largeArc = angle > Math.PI ? 1 : 0;
    const path = [
      `M ${xi1} ${yi1}`, `L ${x1} ${y1}`,
      `A ${R} ${R} 0 ${largeArc} 1 ${x2} ${y2}`,
      `L ${xi2} ${yi2}`,
      `A ${INNER} ${INNER} 0 ${largeArc} 0 ${xi1} ${yi1}`, "Z"
    ].join(" ");
    return { ...d, path, color: STATUS_COLORS[d.status] || FALLBACK_COLORS[i % FALLBACK_COLORS.length] };
  });

  const hovSlice = hov !== null ? slices[hov] : null;

  return (
    <div style={{ display: "flex", gap: 24, alignItems: "flex-start", flexWrap: "wrap" }}>
      {/* Donut + legend */}
      <div style={{ display: "flex", gap: 20, alignItems: "center", flexShrink: 0 }}>
        <div style={{ position: "relative", flexShrink: 0 }}>
          <svg width={SIZE} height={SIZE}>
            {slices.map((s, i) => (
              <path key={i} d={s.path} fill={s.color}
                opacity={hov === null || hov === i ? 1 : 0.35}
                style={{ cursor: "default", transition: "opacity 0.15s" }}
                onMouseEnter={() => setHov(i)} onMouseLeave={() => setHov(null)} />
            ))}
            <text x={CX} y={CY - 7} textAnchor="middle" fontSize="22" fontWeight="500"
              fontFamily="Outfit, sans-serif" fill="#E8E8E8">{total}</text>
            <text x={CX} y={CY + 10} textAnchor="middle" fontSize="8" letterSpacing="2"
              fontFamily="Outfit, sans-serif" fill="#888">ACTIVE</text>
          </svg>
        </div>
        {/* Legend */}
        <div style={{ display: "flex", flexDirection: "column", gap: 7 }}>
          {slices.map((s, i) => (
            <div key={i} style={{ display: "flex", alignItems: "center", gap: 8,
              opacity: hov === null || hov === i ? 1 : 0.35, transition: "opacity 0.15s", cursor: "default" }}
              onMouseEnter={() => setHov(i)} onMouseLeave={() => setHov(null)}>
              <div style={{ width: 7, height: 7, background: s.color, flexShrink: 0 }} />
              <span style={{ fontSize: 10, letterSpacing: "0.08em", color: "#AAA", textTransform: "uppercase" }}>{s.status}</span>
              <span style={{ fontSize: 10, color: "#E8E8E8", fontWeight: 500, marginLeft: "auto", paddingLeft: 10 }}>{s.count}</span>
            </div>
          ))}
        </div>
      </div>

      {/* Project detail panel */}
      <div style={{
        minWidth: 180, maxWidth: 240,
        opacity: hovSlice ? 1 : 0,
        transition: "opacity 0.15s ease",
        pointerEvents: "none",
      }}>
        {hovSlice && (
          <>
            <div style={{
              fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase",
              color: hovSlice.color, fontWeight: 600, marginBottom: 10,
              borderBottom: `1px solid ${hovSlice.color}`, paddingBottom: 5,
            }}>
              {hovSlice.status}
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {hovSlice.projects.map((proj, i) => {
                const name = typeof proj === "string" ? proj : proj.name;
                const pos  = typeof proj === "string" ? [] : (proj.pos || []);
                return (
                  <div key={i}>
                    <div style={{ display: "flex", gap: 7, alignItems: "flex-start" }}>
                      <span style={{ color: hovSlice.color, fontSize: 10, lineHeight: 1.6, flexShrink: 0 }}>—</span>
                      <span style={{ fontSize: 10, color: "#E8E8E8", lineHeight: 1.6, letterSpacing: "0.03em", fontWeight: 500 }}>{name}</span>
                    </div>
                    {pos.length > 0 && (
                      <div style={{ paddingLeft: 17, display: "flex", flexDirection: "column", gap: 2, marginTop: 2 }}>
                        {pos.map((po, j) => (
                          <span key={j} style={{ fontSize: 10, color: "#888", letterSpacing: "0.06em" }}>
                            📎 {po}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// ─── TOOLS ───────────────────────────────────────────────────────────────────
const TOOLS = [
  {
    name: "query_database",
    description:
      "Query a Notion database and return ALL records with full pagination — no record cap. " +
      "Use this to get all projects, vendors, or SKUs. " +
      `Database IDs: projects=${DB.projects}, vendors=${DB.vendors}, skus=${DB.skus}`,
    input_schema: {
      type: "object",
      properties: {
        database_id: { type: "string", description: "The Notion database ID to query" },
        filter: { type: "object", description: "Optional Notion filter object" },
        sorts: { type: "array", description: "Optional sort array" },
      },
      required: ["database_id"],
    },
  },
  {
    name: "get_page",
    description: "Get full details of a single Notion page by its ID.",
    input_schema: {
      type: "object",
      properties: { page_id: { type: "string" } },
      required: ["page_id"],
    },
  },
  {
    name: "create_page",
    description: "Create a new project entry in the Production - Shipping Timeline database.",
    input_schema: {
      type: "object",
      properties: {
        database_id: { type: "string" },
        properties: { type: "object" },
      },
      required: ["database_id", "properties"],
    },
  },
  {
    name: "update_page",
    description: "Update fields on an existing Notion page.",
    input_schema: {
      type: "object",
      properties: {
        page_id: { type: "string" },
        properties: { type: "object" },
      },
      required: ["page_id", "properties"],
    },
  },
  {
    name: "create_rule",
    description:
      "Create a new automation rule in the Rules database. " +
      "Rules are created DISABLED by default — the user must review and enable them manually. " +
      "Always confirm the full rule spec with the user before calling this. " +
      "TRIGGER TYPES: " +
      "  schedule — fires every interval_minutes regardless of where edits happen. PREFERRED for inventory/data checks. trigger_config: {interval_minutes: 15}. " +
      "  status_change — fires only when Status changes via the app (not Notion directly). trigger_config: {field: 'Status', from: 'Shipping', to: 'Received'}. " +
      "  field_change — fires only when a field changes via the app. trigger_config: {field: 'Priority'}. " +
      "  page_created — fires when a new project is created via the app. trigger_config: {}. " +
      "  manual — never fires automatically, play-button only. trigger_config: {}. " +
      "INSTRUCTION RULES: " +
      "  - Be explicit about which database to query (skus or projects), which field to check, and what threshold to use. " +
      "  - For inventory: always filter by Type (e.g. Type = Tins) AND a numeric threshold on EXT. WAREHOUSE. " +
      "  - Never write instructions that delete, archive, or irreversibly modify data. Read and notify only. " +
      "  - Use exact field names — they are case-sensitive. See coordinator_data_schema for the full list.",
    input_schema: {
      type: "object",
      properties: {
        name:           { type: "string", description: "Short human-readable rule name" },
        description:    { type: "string", description: "Plain English explanation of what this rule does" },
        trigger:        { type: "string", enum: ["schedule", "status_change", "field_change", "page_created", "manual"] },
        trigger_config: { type: "object", description: "e.g. {interval_minutes: 15} for schedule, {field: 'Status', from: 'Shipping', to: 'Received'} for status_change, {} for manual" },
        instruction:    { type: "string", description: "Plain English instruction executed when rule fires. Must be specific: which DB, which fields, what threshold, what to post. No destructive operations." },
      },
      required: ["name", "description", "trigger", "trigger_config", "instruction"],
    },
  },
  {
    name: "list_rules",
    description: "List all automation rules in the Rules database.",
    input_schema: { type: "object", properties: {} },
  },
  {
    name: "toggle_rule",
    description: "Enable or disable an existing automation rule by page ID.",
    input_schema: {
      type: "object",
      properties: {
        page_id: { type: "string" },
        enabled: { type: "boolean" },
      },
      required: ["page_id", "enabled"],
    },
  },
  {
    name: "delete_rule",
    description: "Archive/delete an automation rule by page ID.",
    input_schema: {
      type: "object",
      properties: { page_id: { type: "string" } },
      required: ["page_id"],
    },
  },
  {
    name: "update_agent_config",
    description: "Update a block in the Agent Config database — changing how this agent thinks and behaves. " +
      "Each block has a Key (e.g. 'coordinator.behavior'), Section, Content (the prompt text), Order, Active, and Notes. " +
      "Use this when the user asks you to remember something, change your behavior, or update your context. " +
      "Always show the user the proposed new content and get approval before calling this tool. " +
      "After updating, the change takes effect within 5 minutes (next config refresh).",
    input_schema: {
      type: "object",
      properties: {
        page_id: { type: "string", description: "The Notion page ID of the config block to update" },
        content: { type: "string", description: "The new prompt text content for this block" },
        notes:   { type: "string", description: "Optional: update the human-readable notes for this block" },
        active:  { type: "boolean", description: "Optional: enable or disable this block" },
      },
      required: ["page_id", "content"],
    },
  },
  {
    name: "create_agent_config",
    description: "Create a new block in the Agent Config database. Use when the user wants to add new context, " +
      "business rules, or behavioral guidance that doesn't fit an existing block. Always confirm before creating.",
    input_schema: {
      type: "object",
      properties: {
        key:     { type: "string", description: "Unique identifier e.g. 'coordinator.vendor_notes' or 'shared.business_context'" },
        section: { type: "string", enum: ["shared", "pm", "design", "inventory", "coordinator"] },
        content: { type: "string", description: "The prompt text content" },
        order:   { type: "number", description: "Assembly order within section (higher = later)" },
        notes:   { type: "string", description: "Human-readable description of what this block does" },
      },
      required: ["key", "section", "content", "order"],
    },
  },
  {
    name: "list_agent_config",
    description: "List all blocks in the Agent Config database. Use to find a block's page_id before updating it, " +
      "or to show the user an overview of current agent configuration.",
    input_schema: { type: "object", properties: {} },
  },
  {
    name: "post_notification",
    description:
      "Post a message to the user's inbox (the bell icon in the app). " +
      "Use this when you want to create a persistent record of a finding, alert, or summary — for example after checking inventory, " +
      "flagging an overdue project, or completing a task the user asked you to monitor. " +
      "Do NOT use this for conversational responses; only use it when a notification is genuinely warranted.",
    input_schema: {
      type: "object",
      properties: {
        message: {
          type: "string",
          description: "The notification content. Be specific and actionable. Use \\n\\n between sections and • for bullet lists.",
        },
        type: {
          type: "string",
          enum: ["alert", "notification", "summary"],
          description: "alert = urgent action needed, notification = FYI, summary = scheduled report",
        },
        source: {
          type: "string",
          description: "Short label for where this came from, e.g. 'Project Manager' or 'Inventory Check'",
        },
      },
      required: ["message"],
    },
  },
  {
    name: "list_notifications",
    description: "List recent messages from the user's inbox. Use this to check what alerts have been posted, " +
      "or to give the user a summary of pending inbox items without them having to open the inbox.",
    input_schema: {
      type: "object",
      properties: {
        status: {
          type: "string",
          enum: ["unread", "read", "archived"],
          description: "Filter by notification status. Omit to get all non-deleted notifications.",
        },
      },
    },
  },
];

// PM-only tool list — excludes automation and config tools to keep prompts lean
const PM_TOOLS = TOOLS.filter(t => ["query_database", "get_page", "create_page", "update_page"].includes(t.name));


// ─── SYSTEM PROMPT ────────────────────────────────────────────────────────────
// System prompt is section-aware — built per call in runAgent via buildSystemPrompt(DB, section)

// ─── WORKER CALLS ─────────────────────────────────────────────────────────────
// Fetches ALL pages from a Notion database, handling pagination automatically
async function queryAll(databaseId, filter = undefined) {
  let results = [];
  let cursor = undefined;
  while (true) {
    const body = { database_id: databaseId };
    if (filter) body.filter = filter;
    if (cursor) body.start_cursor = cursor;
    const res = await fetch(`${WORKER_URL}/query`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
    const data = await res.json();
    if (data.error) { window.dispatchEvent(new CustomEvent('notion-status', { detail: { ok: false } })); throw new Error(JSON.stringify(data.error)); }
    results = results.concat(data.results || []);
    if (!data.has_more) break;
    cursor = data.next_cursor;
  }
  window.dispatchEvent(new CustomEvent('notion-status', { detail: { ok: true } }));
  return results;
}

// Agent config is loaded via fetchAgentConfig / buildDynamicPrompt from agent-config.js
// (imported at the top of this file). Those functions maintain their own 5-minute cache
// and fetch full page body content (no 2000-char limit). Use them throughout.

// Module-level fire count cache: seeded by checkScheduledRules so executeQueueItem
// can increment without an extra GET call (eliminates the N+1 pattern).
const _ruleFireCounts = new Map();

async function callWorker(toolName, toolInput) {
  async function workerFetch(url, options = {}) {
    const res = await fetch(url, options);
    const json = await res.json().catch(() => ({ error: `HTTP ${res.status}: non-JSON response` }));
    if (!res.ok) return { error: `HTTP ${res.status}`, details: json };
    return json;
  }

  if (toolName === "query_database") {
    try {
      const results = await queryAll(toolInput.database_id, toolInput.filter);
      return { results, object: "list" };
    } catch (err) {
      return { error: err.message };
    }
  }
  if (toolName === "get_page") {
    return workerFetch(`${WORKER_URL}/page/${toolInput.page_id}`);
  }
  if (toolName === "create_page") {
    return workerFetch(`${WORKER_URL}/page`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        parent: { database_id: toolInput.database_id },
        properties: toolInput.properties,
      }),
    });
  }
  if (toolName === "update_page") {
    return workerFetch(`${WORKER_URL}/page/${toolInput.page_id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ properties: toolInput.properties }),
    });
  }
  if (toolName === "create_rule") {
    const props = {
      Name:            { title: [{ text: { content: toolInput.name } }] },
      Description:     { rich_text: [{ text: { content: toolInput.description } }] },
      Trigger:         { select: { name: toolInput.trigger } },
      "Trigger Config":{ rich_text: [{ text: { content: JSON.stringify(toolInput.trigger_config || {}) } }] },
      Action:          { select: { name: "run_instruction" } },
      "Action Config": { rich_text: [{ text: { content: JSON.stringify({ instruction: toolInput.instruction }) } }] },
      Enabled:         { checkbox: false }, // ALWAYS disabled on creation — user reviews and enables manually
      "Created By":    { rich_text: [{ text: { content: "Coordinator" } }] },
      "Fire Count":    { number: 0 },
    };
    return workerFetch(`${WORKER_URL}/page`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ parent: { database_id: DB.rules }, properties: props }),
    });
  }
  if (toolName === "list_rules") {
    try {
      const results = await queryAll(DB.rules);
      return { results, object: "list" };
    } catch (err) { return { error: err.message }; }
  }
  if (toolName === "toggle_rule") {
    return workerFetch(`${WORKER_URL}/page/${toolInput.page_id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ properties: { Enabled: { checkbox: toolInput.enabled } } }),
    });
  }
  if (toolName === "delete_rule") {
    return workerFetch(`${WORKER_URL}/page/${toolInput.page_id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ archived: true }),
    });
  }
  if (toolName === "post_notification") {
    try {
      await postNotification({
        message: toolInput.message,
        type: toolInput.type || "notification",
        source: toolInput.source || "Assistant",
      });
      return { ok: true, posted: true };
    } catch (err) {
      return { error: err.message };
    }
  }
  if (toolName === "list_notifications") {
    try {
      const filter = toolInput.status
        ? { property: "Status", select: { equals: toolInput.status } }
        : undefined;
      const pages = await queryAll(DB.notifications, filter);
      return {
        notifications: pages.slice(0, 50).map(p => ({
          id: p.id,
          message: p.properties?.Message?.title?.[0]?.plain_text || "",
          type:    p.properties?.Type?.select?.name || "notification",
          status:  p.properties?.Status?.select?.name || "unread",
          source:  p.properties?.Source?.rich_text?.[0]?.plain_text || "",
          createdAt: p.properties?.["Created At"]?.date?.start || p.created_time || "",
        })),
      };
    } catch (err) {
      return { error: err.message };
    }
  }
  if (toolName === "update_agent_config") {
    return workerFetch(`${WORKER_URL}/page/${toolInput.page_id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ properties: {
        Content: { rich_text: [{ text: { content: (toolInput.content || "").slice(0, 2000) } }] },
        ...(toolInput.notes !== undefined ? { Notes: { rich_text: [{ text: { content: toolInput.notes } }] } } : {}),
        ...(toolInput.active !== undefined ? { Active: { checkbox: toolInput.active } } : {}),
      }}),
    });
  }
  if (toolName === "create_agent_config") {
    return workerFetch(`${WORKER_URL}/page`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        parent: { database_id: DB.agentConfig },
        properties: {
          Name:    { title: [{ text: { content: toolInput.key } }] },
          Section: { select: { name: toolInput.section || "shared" } },
          Content: { rich_text: [{ text: { content: (toolInput.content || "").slice(0, 2000) } }] },
          Order:   { number: toolInput.order || 50 },
          Active:  { checkbox: true },
          ...(toolInput.notes ? { Notes: { rich_text: [{ text: { content: toolInput.notes } }] } } : {}),
        },
      }),
    });
  }
  if (toolName === "list_agent_config") {
    try {
      const pages = await queryAll(DB.agentConfig);
      return {
        blocks: pages.map(p => ({
          id:      p.id,
          key:     p.properties?.Name?.title?.[0]?.plain_text || "",
          section: p.properties?.Section?.select?.name || "",
          active:  p.properties?.Active?.checkbox ?? false,
          order:   p.properties?.Order?.number ?? 0,
          notes:   p.properties?.Notes?.rich_text?.[0]?.plain_text || "",
          content: (p.properties?.Content?.rich_text?.[0]?.plain_text || "").slice(0, 200) + "…",
        })),
      };
    } catch (err) {
      return { error: err.message };
    }
  }
  return { error: `Unknown tool: ${toolName}` };
}

// ─── NOTIFICATION HELPERS ─────────────────────────────────────────────────────
async function notifFetch(method, path, body) {
  const res = await fetch(`${WORKER_URL}${path}`, {
    method,
    headers: { "Content-Type": "application/json" },
    ...(body ? { body: JSON.stringify(body) } : {}),
  });
  return res.json().catch(() => ({ error: `HTTP ${res.status}` }));
}

// Create a notification in Notion. Type: "notification" | "alert" | "summary"
async function postNotification({ message, type = "notification", source = "Automation", projectName = "" }) {
  const props = {
    Message:      { title: [{ text: { content: message.slice(0, 2000) } }] },
    Type:         { select: { name: type } },
    Status:       { select: { name: "unread" } },
    Source:       { rich_text: [{ text: { content: source } }] },
    "Project":    { rich_text: [{ text: { content: projectName } }] },
    "Created At": { date: { start: new Date().toISOString() } },
  };
  return notifFetch("POST", "/page", {
    parent: { database_id: DB.notifications },
    properties: props,
  });
}

// ─── MODULE-LEVEL CHANGELOG WRITER ───────────────────────────────────────────
// Shared by handleRun (manual triggers) and executeQueueItem (queue triggers).
// Appends a one-line entry to today's Automation Changelog row.
// Uses a title filter so we only fetch today's row — not all rows.
async function writeChangelog(ruleName, summary, isError = false) {
  try {
    const time  = new Date().toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" });
    const today = new Date().toISOString().split("T")[0];
    const bullet = `${ruleName} ran — ${summary}. ${time}\n`;

    // Fetch only today's row via title filter (avoids loading the full changelog)
    const rows = await queryAll(DB.changelog, {
      property: "Date",
      title: { equals: today },
    });
    const existing = rows[0];

    if (existing) {
      const current = existing.properties.Changes?.rich_text?.map(r => r.plain_text).join("") || "";
      const fired   = existing.properties["Rules Fired"]?.number || 0;
      const errText = existing.properties.Errors?.rich_text?.map(r => r.plain_text).join("") || "";
      await fetch(`${WORKER_URL}/page/${existing.id}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: {
          Changes:       { rich_text: [{ text: { content: (current + bullet).slice(-2000) } }] },
          "Rules Fired": { number: fired + (isError ? 0 : 1) },
          ...(isError ? { Errors: { rich_text: [{ text: { content: (errText + bullet).slice(-2000) } }] } } : {}),
        }}),
      });
    } else {
      await fetch(`${WORKER_URL}/page`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          parent: { database_id: DB.changelog },
          properties: {
            Date:          { title: [{ text: { content: today } }] },
            Changes:       { rich_text: [{ text: { content: bullet } }] },
            "Rules Fired": { number: isError ? 0 : 1 },
            ...(isError ? { Errors: { rich_text: [{ text: { content: bullet } }] } } : {}),
          },
        }),
      });
    }
    console.log("[writeChangelog] wrote:", bullet.trim());
  } catch (e) {
    console.error("[writeChangelog] failed:", e.message, e);
  }
}

// Strips a slow-path Claude response down to one plain sentence for the changelog.
// Claude often returns markdown with bullet points, bold text, multiple paragraphs —
// this takes only the first real sentence and removes all markdown formatting.
function cleanChangelogSummary(text) {
  if (!text) return "executed";
  let s = text
    .replace(/[*_#`]/g, "")
    .replace(/\r\n|\r|\n/g, " ")
    .replace(/\s{2,}/g, " ")
    .trim();
  // Take only the first sentence
  const m = s.match(/^(.+?[.!?])(?:\s|$)/);
  if (m) s = m[1].trim();
  // Strip leading markdown symbols leftover
  s = s.replace(/^[\s\*_#\-\d\.]+/, "").trim();
  // Hard cap at 200 chars
  if (s.length > 200) s = s.slice(0, 197) + "\u2026";
  return s || "executed";
}

// Fetch all non-deleted notifications, newest first
async function fetchNotifications({ includeDeleted = false } = {}) {
  const filter = includeDeleted ? undefined : {
    property: "Status",
    select: { does_not_equal: "permanently_deleted" },
  };
  const pages = await queryAll(DB.notifications, filter);
  return pages
    .map(p => {
      const props = p.properties || {};
      return {
        id:          p.id,
        message:     props.Message?.title?.[0]?.plain_text || "",
        type:        props.Type?.select?.name || "notification",
        status:      props.Status?.select?.name || "unread",
        source:      props.Source?.rich_text?.[0]?.plain_text || "",
        project:     props["Project"]?.rich_text?.[0]?.plain_text || "",
        createdAt:   props["Created At"]?.date?.start || p.created_time || "",
      };
    })
    .sort((a, b) => (b.createdAt > a.createdAt ? 1 : -1));
}

async function updateNotifStatus(pageId, status) {
  return notifFetch("PATCH", `/page/${pageId}`, {
    properties: { Status: { select: { name: status } } },
  });
}

async function permanentlyDeleteNotif(pageId) {
  return fetch(`${WORKER_URL}/page/${pageId}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ archived: true }),
  });
}


// ─── SHARED AUTOMATION UTILITIES ─────────────────────────────────────────────

// Universal Notion property reader — works on any property type.
// Used by fast-path template resolution in both AutomationsPanel and executeQueueItem.
function readProp(prop) {
  if (!prop) return null;
  if (prop.type === "title")     return prop.title?.[0]?.plain_text ?? null;
  if (prop.type === "number")    return prop.number ?? null;
  if (prop.type === "rich_text") return prop.rich_text?.[0]?.plain_text ?? null;
  if (prop.type === "select")    return prop.select?.name ?? null;
  if (prop.type === "status")    return prop.status?.name ?? null;
  if (prop.type === "checkbox")  return prop.checkbox ? "Yes" : "No";
  if (prop.type === "date")      return prop.date?.start ?? null;
  if (prop.type === "url")       return prop.url ?? null;
  if (prop.type === "email")     return prop.email ?? null;
  if (prop.type === "phone_number") return prop.phone_number ?? null;
  return null;
}

// Formats a Notion last_edited_time ISO string into a human-readable relative date.
// Used by Inventory, Design, and PM table views.
function formatUpdated(iso) {
  if (!iso) return "—";
  const d = new Date(iso), now = new Date();
  const days = Math.floor((now - d) / 86400000);
  if (days === 0) return "today";
  if (days === 1) return "yesterday";
  if (days < 7)  return `${days}d ago`;
  return d.toLocaleDateString("en-US", { month: "short", day: "numeric" });
}

// Tools and system prompt for the automation slow-path executor (Haiku agent).
// Defined once here so AutomationsPanel and executeQueueItem share the same spec.
const AUTO_TOOLS = [
  {
    name: "query_database",
    description:
      `Query a Notion database and return all matching records. ` +
      `Available databases: skus=${DB.skus} (inventory / SKU records), projects=${DB.projects} (production runs). ` +
      `Use filter to narrow results — always filter by Type for inventory queries (e.g. Type = Tins).`,
    input_schema: {
      type: "object",
      properties: {
        database_id: { type: "string" },
        filter:      { type: "object", description: "Optional Notion filter" },
        sorts:       { type: "array",  description: "Optional sort array" },
      },
      required: ["database_id"],
    },
  },
  {
    name: "post_notification",
    description:
      "Post ONE message to the user's inbox. Call this ONCE only, after you have gathered all data. " +
      "The message appears under the bell icon in the app. " +
      "Format: opening line (what was found), bullet list of items with quantities, closing action recommendation. " +
      "Separate sections with \\n\\n. Use • for bullets.",
    input_schema: {
      type: "object",
      properties: {
        message: {
          type: "string",
          description: "Full notification text. Keep it actionable and specific.",
        },
        type: {
          type: "string",
          enum: ["alert", "notification", "summary"],
          description: "Message urgency level. Default: alert",
        },
      },
      required: ["message"],
    },
  },
];

// System prompt for the automation executor Haiku agent (slow path).
// Must always call post_notification exactly once.
const AUTOMATION_SYSTEM = `You are an automation executor for a hemp production management system.

Your only job: gather the data specified in the instruction, then post ONE notification to the inbox.

REQUIRED STEPS:
1. Call query_database with the appropriate filter to get the relevant data.
2. Review the results. If nothing matches the criteria (e.g. no low-stock items), still call post_notification with a brief "all clear" message.
3. Call post_notification ONCE with a clear, actionable message.
4. After all tool calls, respond with exactly ONE sentence summarizing what happened: "Scanned X records, found Y below threshold, posted alert."

NOTIFICATION FORMAT:
- First line: clear statement of what was found (e.g. "3 SKUs are below the 15,000-unit threshold")
- Bullet list: each affected item with its current quantity
- Final line: recommended next action
- Use \\n\\n between sections and • for bullets

IMPORTANT:
- You MUST call post_notification — never skip it, even if results are empty
- Never call post_notification more than once
- Never include raw Notion IDs, page IDs, or technical details in the notification
- Use exact field names as they appear in the database`;

const BAR_COLORS = ["#FF4800","#FF8C42","#FFB347","#FFC97A","#2A6B38","#5BAD6F","#1C5C8A","#3A8FCC","#8B7355","#A0926E"];

function VendorBar({ vendorData }) {
  const [hov, setHov] = React.useState(null);
  if (!vendorData || vendorData.length === 0) return null;
  const max = vendorData[0].count;
  const hovItem = hov !== null ? vendorData[hov] : null;

  return (
    <div style={{ display: "flex", gap: 24, alignItems: "flex-start" }}>
      {/* Bars */}
      <div style={{ display: "flex", flexDirection: "column", gap: 8, flex: 1, maxWidth: 400 }}>
        {vendorData.map((d, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", gap: 10 }}
            onMouseEnter={() => setHov(i)} onMouseLeave={() => setHov(null)}>
            <div style={{
              width: 110, fontSize: 10, letterSpacing: "0.1em",
              color: hov === i ? "#E8E8E8" : "#AAA",
              textTransform: "uppercase", textAlign: "right", flexShrink: 0,
              overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
              transition: "color 0.15s",
            }}>
              {d.vendor}
            </div>
            <div style={{ flex: 1, height: 14, background: "#252525", position: "relative" }}>
              <div style={{
                position: "absolute", left: 0, top: 0, height: "100%",
                width: `${(d.count / max) * 100}%`,
                background: BAR_COLORS[i % BAR_COLORS.length],
                opacity: hov === null || hov === i ? 1 : 0.25,
                transition: "all 0.2s ease",
              }} />
            </div>
            <div style={{
              width: 20, fontSize: 10, fontWeight: 600,
              color: hov === i ? C.orange : "#E8E8E8",
              textAlign: "right", flexShrink: 0, transition: "color 0.15s",
            }}>
              {d.count}
            </div>
          </div>
        ))}
      </div>

      {/* Project detail panel */}
      <div style={{
        minWidth: 180, maxWidth: 220,
        opacity: hovItem ? 1 : 0,
        transition: "opacity 0.15s ease",
        pointerEvents: "none",
      }}>
        {hovItem && (
          <>
            <div style={{
              fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase",
              color: BAR_COLORS[hov % BAR_COLORS.length], fontWeight: 600,
              marginBottom: 10,
              borderBottom: `1px solid ${BAR_COLORS[hov % BAR_COLORS.length]}`,
              paddingBottom: 5,
            }}>
              {hovItem.vendor}
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
              {hovItem.projects.map((name, i) => (
                <div key={i} style={{ display: "flex", gap: 7, alignItems: "flex-start" }}>
                  <span style={{ color: BAR_COLORS[hov % BAR_COLORS.length], fontSize: 10, lineHeight: 1.6, flexShrink: 0 }}>—</span>
                  <span style={{ fontSize: 10, color: "#E8E8E8", lineHeight: 1.6, letterSpacing: "0.03em" }}>{name}</span>
                </div>
              ))}
            </div>
          </>
        )}
      </div>
    </div>
  );
}



// ─── MONTH CALENDAR ──────────────────────────────────────────────────────────
const PHASE_COLORS = {
  design:     { bar: "#FF4800", label: "Design" },
  production: { bar: "#2A6B38", label: "Production" },
  shipping:   { bar: "#1C5C8A", label: "Shipping" },
  target:     { bar: "#9A8E82", label: "Target" },
};

function MonthCalendar({ projects }) {
  const [hov, setHov] = React.useState(null); // { row, phase }

  const now = new Date(); now.setHours(0,0,0,0);
  const windowStart = new Date(now); windowStart.setDate(now.getDate() - 29);
  const DAY_MS = 86400000;
  const daysInMonth = 30;
  const days = Array.from({ length: 30 }, (_, i) => {
    const d = new Date(windowStart); d.setDate(windowStart.getDate() + i); return d;
  });

  const toTs = (str) => str ? new Date(str + "T00:00:00").getTime() : null;
  const clampTs = (ts) => Math.max(windowStart.getTime(), Math.min(now.getTime(), ts));

  // clampDay now returns pixel offset index (0-29)
  const clampDay = (str, fallbackIdx) => {
    if (!str) return fallbackIdx;
    const ts = new Date(str + "T00:00:00").getTime();
    if (ts < windowStart.getTime()) return 0;
    if (ts > now.getTime()) return 29;
    return Math.round((ts - windowStart.getTime()) / DAY_MS);
  };

  const hasAnyDateInWindow = (p) => {
    const ranges = [
      [p.designStart, p.designEnd], [p.productionStart, p.productionEnd],
      [p.shippingStart, p.shippingEnd], [p.targetDate, p.targetDate],
    ];
    return ranges.some(([s, e]) => {
      const sTs = toTs(s), eTs = toTs(e || s);
      if (!sTs && !eTs) return false;
      const rS = sTs || eTs, rE = eTs || sTs;
      return rS <= now.getTime() && rE >= windowStart.getTime();
    });
  };

  const visible = projects.filter(hasAnyDateInWindow);

  const today = 29; // always last column
  const COL = 22; // px per day column

  return (
    <div style={{ overflowX: "auto", paddingBottom: 4 }}>
      {/* Month header */}
      <div style={{ fontSize: 9, letterSpacing: "0.22em", color: "#888",
        textTransform: "uppercase", marginBottom: 12,
        position: "sticky", left: 0 }}>
        LAST 30 DAYS — PROJECT TIMELINES
      </div>

      {/* Phase legend */}
      <div style={{ display: "flex", gap: 16, marginBottom: 14, flexWrap: "wrap",
        position: "sticky", left: 0 }}>
        {Object.entries(PHASE_COLORS).map(([key, { bar, label }]) => (
          <div key={key} style={{ display: "flex", alignItems: "center", gap: 5 }}>
            <div style={{ width: 16, height: 4, background: bar }} />
            <span style={{ fontSize: 9, letterSpacing: "0.1em", color: "#AAA",
              textTransform: "uppercase" }}>{label}</span>
          </div>
        ))}
      </div>

      <div style={{ minWidth: daysInMonth * COL + 160 }}>
        {/* Day headers */}
        <div style={{ display: "flex", marginBottom: 4 }}>
          <div style={{ width: 160, flexShrink: 0, position: "sticky", left: 0, zIndex: 4, background: "#1E1E1E" }} />
          {days.map((d, i) => (
            <div key={i} style={{
              width: COL, flexShrink: 0, textAlign: "center",
              fontSize: 8, letterSpacing: "0.05em",
              color: i === today ? C.orange : "#888",
              fontWeight: i === today ? 700 : 400,
            }}>{d.getDate()}</div>
          ))}
        </div>

        {/* Today line helper */}
        <div style={{ position: "relative" }}>
          {/* Rows */}
          {visible.length === 0 ? (
            <div style={{ fontSize: 10, color: "#888", letterSpacing: "0.1em",
              textTransform: "uppercase", padding: "12px 0" }}>
              No projects with dates in {monthName}
            </div>
          ) : visible.map((p, ri) => {
            const phases = [
              { key: "design",     start: p.designStart,     end: p.designEnd,     single: false },
              { key: "production", start: p.productionStart, end: p.productionEnd, single: false },
              { key: "shipping",   start: p.shippingStart,   end: p.shippingEnd,   single: false },
              { key: "target",     start: p.targetDate,      end: p.targetDate,    single: true },
            ].filter(ph => ph.start || ph.end);

            return (
              <div key={ri} style={{ display: "flex", alignItems: "center",
                marginBottom: 6, minHeight: 22 }}>
                {/* Project name — sticky */}
                <div style={{
                  width: 160, flexShrink: 0, paddingRight: 12,
                  fontSize: 10, color: "#E8E8E8", letterSpacing: "0.04em",
                  overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                  textAlign: "right",
                  position: "sticky", left: 0, zIndex: 3,
                  background: "#1E1E1E",
                }}>
                  {p.name}
                </div>

                {/* Timeline track */}
                <div style={{ display: "flex", position: "relative",
                  height: 22, flex: 1 }}>
                  {/* Day grid lines */}
                  {days.map((d, i) => (
                    <div key={i} style={{
                      position: "absolute", left: i * COL, top: 0,
                      width: 1, height: "100%",
                      background: i === today ? "rgba(255,72,0,0.2)" : "rgba(255,255,255,0.04)",
                    }} />
                  ))}

                  {/* Phase bars */}
                  {phases.map(({ key, start, end, single }) => {
                    const s = clampDay(start, end ? clampDay(end, 0) : 0);
                    const e = clampDay(end, start ? clampDay(start, 29) : 29);
                    const left = s * COL;
                    const width = single ? 6 : Math.max((e - s + 1) * COL, 6);
                    const isHov = hov?.row === ri && hov?.phase === key;
                    const { bar } = PHASE_COLORS[key];
                    return (
                      <div
                        key={key}
                        onMouseEnter={() => setHov({ row: ri, phase: key })}
                        onMouseLeave={() => setHov(null)}
                        style={{
                          position: "absolute",
                          left, top: single ? 7 : 4,
                          width, height: single ? 8 : 14,
                          background: bar,
                          borderRadius: single ? "50%" : 0,
                          opacity: isHov ? 1 : 0.75,
                          cursor: "default",
                          transition: "opacity 0.1s",
                          zIndex: isHov ? 2 : 1,
                          boxShadow: isHov ? `0 0 0 2px ${bar}44` : "none",
                        }}
                      />
                    );
                  })}

                  {/* Hover tooltip */}
                  {hov?.row === ri && (() => {
                    const ph = phases.find(p => p.key === hov.phase);
                    if (!ph) return null;
                    const { label, bar } = PHASE_COLORS[hov.phase];
                    const s = clampDay(ph.start, 1);
                    const tipLeft = Math.min(s * COL, daysInMonth * COL - 120);
                    const text = ph.single
                      ? `${label}: ${ph.start}`
                      : `${label}: ${ph.start || "?"} → ${ph.end || "?"}`;
                    return (
                      <div style={{
                        position: "absolute", top: -24, left: tipLeft,
                        background: "#E8E8E8", color: "#1E1E1E",
                        fontSize: 9, letterSpacing: "0.08em", padding: "3px 7px",
                        whiteSpace: "nowrap", pointerEvents: "none", zIndex: 10,
                      }}>
                        {text}
                      </div>
                    );
                  })()}
                </div>
              </div>
            );
          })}

          {/* Today line (last day = rightmost column) */}
          <div style={{
            position: "absolute", top: 0, bottom: 0,
            left: 160 + today * COL,
            width: 1, background: "rgba(255,72,0,0.35)",
            pointerEvents: "none",
          }} />
        </div>
      </div>
    </div>
  );
}


// ─── PO ANALYSIS REPORT ──────────────────────────────────────────────────────
function POAnalysisReport({ report }) {
  const [expandedProject, setExpandedProject] = React.useState(null);

  // report: { projects: [{ projectName, status, vendor, skuLines: [{ sku, description, qty }], error? }] }
  const { projects = [] } = report;

  const hasErrors = projects.some(p => p.error);

  return (
    <div style={{ fontFamily: FONT }}>
      {/* Header */}
      <div style={{ fontSize: 9, letterSpacing: "0.22em", color: "#888",
        textTransform: "uppercase", marginBottom: 20 }}>
        PO Analysis — {projects.length} Project{projects.length !== 1 ? "s" : ""} with Purchase Orders
      </div>

      {/* Per-Project Breakdown */}
      <div>
        <div style={{ fontSize: 10, letterSpacing: "0.18em", color: "#888",
          textTransform: "uppercase", marginBottom: 10 }}>By Project</div>
        {projects.map((proj, i) => {
          const isOpen = expandedProject === i;
          const statusColor = {
            "In Production": C.green, "Shipping": "#1C5C8A", "Design": C.orange,
            "Waiting on Vendor": "#FFB347", "Waiting on Deposit": "#FF8C42",
            "Awaiting PO": "#FFC97A", "Quality Check": "#5BAD6F",
          }[proj.status] || "#888";

          return (
            <div key={i} style={{ marginBottom: 6, border: `1px solid #333` }}>
              {/* Row header — clickable */}
              <div
                onClick={() => setExpandedProject(isOpen ? null : i)}
                style={{ display: "flex", alignItems: "center", justifyContent: "space-between",
                  padding: "8px 12px", background: "#252525", cursor: "pointer",
                  userSelect: "none" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <span style={{ fontSize: 10, fontWeight: 600, color: "#E8E8E8",
                    letterSpacing: "0.04em" }}>{proj.projectName}</span>
                  {proj.vendor && (
                    <span style={{ fontSize: 9, color: "#888",
                      letterSpacing: "0.06em" }}>{proj.vendor}</span>
                  )}
                </div>
                <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ fontSize: 10, letterSpacing: "0.12em",
                    textTransform: "uppercase", color: statusColor, fontWeight: 600 }}>
                    {proj.status || "—"}
                  </span>
                  {proj.error ? (
                    <span style={{ fontSize: 10, color: C.orangeDim, letterSpacing: "0.08em" }}
                      title={proj.error}>
                      ⚠ {proj.error.startsWith("Fetch failed") ? "fetch error" : proj.error.startsWith("Exception") ? "network error" : proj.error.startsWith("HTTP") || proj.error.startsWith("API error") ? "api error" : "parse error"}
                    </span>
                  ) : (
                    <span style={{ fontSize: 9, color: "#888" }}>{isOpen ? "▲" : "▼"}</span>
                  )}
                </div>
              </div>
              {/* Line items */}
              {isOpen && !proj.error && proj.skuLines?.length > 0 && (
                <div style={{ background: "#2D2D2D" }}>
                  {/* Sub-header */}
                  <div style={{ display: "grid", gridTemplateColumns: "1fr 2fr 80px",
                    padding: "5px 12px", borderBottom: `1px solid #333`,
                    background: "#222222" }}>
                    {["SKU", "Description", "Qty"].map((h, j) => (
                      <div key={j} style={{ fontSize: 10, letterSpacing: "0.16em",
                        color: "#888", textTransform: "uppercase" }}>{h}</div>
                    ))}
                  </div>
                  {proj.skuLines.map((line, j) => (
                    <div key={j} style={{ display: "grid", gridTemplateColumns: "1fr 2fr 80px",
                      padding: "6px 12px",
                      borderBottom: j < proj.skuLines.length - 1 ? `1px solid #333` : "none" }}>
                      <div style={{ fontSize: 10, color: C.orange,
                        letterSpacing: "0.04em" }}>{line.sku || "—"}</div>
                      <div style={{ fontSize: 10, color: "#AAA",
                        letterSpacing: "0.04em" }}>{line.description || "—"}</div>
                      <div style={{ fontSize: 10, color: "#E8E8E8",
                        fontWeight: 600 }}>{(line.qty || 0).toLocaleString()}</div>
                    </div>
                  ))}
                </div>
              )}
              {isOpen && proj.error && (
                <div style={{ padding: "8px 12px", fontSize: 10, color: C.orangeDim,
                  background: "#2D2D2D", letterSpacing: "0.04em", fontFamily: FONT }}>
                  {proj.error}
                  <div style={{ marginTop: 4, fontSize: 9, color: "#888" }}>
                    Check browser console for full error details.
                  </div>
                </div>
              )}
              {isOpen && !proj.error && (!proj.skuLines || proj.skuLines.length === 0) && (
                <div style={{ padding: "8px 12px", fontSize: 10, color: "#888",
                  background: "#2D2D2D", letterSpacing: "0.04em" }}>
                  No line items found in PO.
                </div>
              )}
            </div>
          );
        })}
      </div>

      {hasErrors && (
        <div style={{ marginTop: 12, fontSize: 9, color: "#888", letterSpacing: "0.08em" }}>
          Some POs could not be parsed. They may be scanned images or have non-standard formatting.
        </div>
      )}
    </div>
  );
}

async function fetchMonthData() {
  const allPages = await queryAll(DB.projects);

  const now = new Date(); now.setHours(0,0,0,0);
  const windowStart = new Date(now); windowStart.setDate(now.getDate() - 29);

  const projects = [];
  for (const page of allPages) {
    const props = page.properties || {};
    const status = props.Status?.select?.name;
    if (status === "Delivered" || status === "Cancelled") continue;

    // Get project name
    let name = "Untitled";
    for (const key of Object.keys(props)) {
      if (props[key]?.type === "title" && props[key].title?.[0]?.plain_text) {
        name = props[key].title[0].plain_text; break;
      }
    }

    // Helper to get date range from any property matching keywords
    const getRange = (...keywords) => {
      for (const key of Object.keys(props)) {
        const lk = key.toLowerCase();
        if (keywords.some(kw => lk.includes(kw)) && props[key]?.date) {
          return { start: props[key].date.start || null, end: props[key].date.end || null };
        }
      }
      return { start: null, end: null };
    };

    const design     = getRange("design");
    const production = getRange("production");
    const shipping   = getRange("shipping");
    const target     = getRange("target", "in-hands", "in hands", "inhand");

    projects.push({
      name, status,
      designStart:     design.start,     designEnd:     design.end,
      productionStart: production.start, productionEnd: production.end,
      shippingStart:   shipping.start,   shippingEnd:   shipping.end,
      targetDate:      target.start,
    });
  }
  return { projects };
}


// ─── TWO WEEK CALENDAR ───────────────────────────────────────────────────────
function TwoWeekCalendar({ projects }) {
  const [hov, setHov] = React.useState(null);

  const now = new Date();
  now.setHours(0, 0, 0, 0);
  const days = Array.from({ length: 30 }, (_, i) => {
    const d = new Date(now);
    d.setDate(now.getDate() + i);
    return d;
  });
  const start = days[0];
  const end   = days[29];

  const toTs = (str) => str ? new Date(str + "T00:00:00").getTime() : null;
  const clampTs = (ts) => Math.max(start.getTime(), Math.min(end.getTime(), ts));

  const DAY_MS = 86400000;
  const COL = 26; // px per day

  const dayLabel = (d) => {
    const wd = ["SU","MO","TU","WE","TH","FR","SA"][d.getDay()];
    return { wd, date: d.getDate() };
  };

  const hasPhaseInWindow = (p) => {
    const ranges = [
      [p.designStart, p.designEnd],
      [p.productionStart, p.productionEnd],
      [p.shippingStart, p.shippingEnd],
      [p.targetDate, p.targetDate],
    ];
    return ranges.some(([s, e]) => {
      const sTs = toTs(s), eTs = toTs(e || s);
      if (!sTs && !eTs) return false;
      const rS = sTs || eTs, rE = eTs || sTs;
      return rS <= end.getTime() && rE >= start.getTime();
    });
  };

  const visible = projects.filter(hasPhaseInWindow);

  return (
    <div style={{ overflowX: "auto", paddingBottom: 4 }}>
      {/* Title */}
      <div style={{ fontSize: 9, letterSpacing: "0.22em", color: "#888",
        textTransform: "uppercase", marginBottom: 12, position: "sticky", left: 0 }}>
        NEXT 30 DAYS — PROJECT TIMELINES
      </div>

      {/* Legend */}
      <div style={{ display: "flex", gap: 16, marginBottom: 14, flexWrap: "wrap",
        position: "sticky", left: 0 }}>
        {Object.entries(PHASE_COLORS).map(([key, { bar, label }]) => (
          <div key={key} style={{ display: "flex", alignItems: "center", gap: 5 }}>
            <div style={{ width: 16, height: 4, background: bar }} />
            <span style={{ fontSize: 9, letterSpacing: "0.1em", color: "#AAA",
              textTransform: "uppercase" }}>{label}</span>
          </div>
        ))}
      </div>

      <div style={{ minWidth: 30 * COL + 160 }}>
        {/* Day headers */}
        <div style={{ display: "flex", marginBottom: 4 }}>
          <div style={{ width: 160, flexShrink: 0, position: "sticky", left: 0,
            zIndex: 4, background: "#1E1E1E" }} />
          {days.map((d, i) => {
            const { wd, date } = dayLabel(d);
            const isToday = i === 0;
            return (
              <div key={i} style={{ width: COL, flexShrink: 0, textAlign: "center" }}>
                <div style={{ fontSize: 7, letterSpacing: "0.06em",
                  color: isToday ? C.orange : "#666", textTransform: "uppercase" }}>{wd}</div>
                <div style={{ fontSize: 9, fontWeight: isToday ? 700 : 400,
                  color: isToday ? C.orange : "#888" }}>{date}</div>
              </div>
            );
          })}
        </div>

        {/* Rows */}
        <div style={{ position: "relative" }}>
          {visible.length === 0 ? (
            <div style={{ fontSize: 10, color: "#888", letterSpacing: "0.1em",
              textTransform: "uppercase", padding: "12px 0" }}>
              No projects with dates in the next 30 days
            </div>
          ) : visible.map((p, ri) => {
            const phases = [
              { key: "design",     start: p.designStart,     end: p.designEnd     },
              { key: "production", start: p.productionStart, end: p.productionEnd },
              { key: "shipping",   start: p.shippingStart,   end: p.shippingEnd   },
              { key: "target",     start: p.targetDate,      end: p.targetDate,   single: true },
            ].filter(ph => {
              const sTs = toTs(ph.start), eTs = toTs(ph.end || ph.start);
              if (!sTs && !eTs) return false;
              const rS = sTs || eTs, rE = eTs || sTs;
              return rS <= end.getTime() && rE >= start.getTime();
            });

            return (
              <div key={ri} style={{ display: "flex", alignItems: "center",
                marginBottom: 6, minHeight: 24 }}>
                {/* Sticky name */}
                <div style={{
                  width: 160, flexShrink: 0, paddingRight: 12,
                  fontSize: 10, color: "#E8E8E8", letterSpacing: "0.04em",
                  overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                  textAlign: "right", position: "sticky", left: 0, zIndex: 3,
                  background: "#1E1E1E",
                }}>{p.name}</div>

                {/* Track */}
                <div style={{ display: "flex", position: "relative",
                  height: 24, width: 30 * COL }}>
                  {/* Grid lines */}
                  {days.map((d, i) => (
                    <div key={i} style={{
                      position: "absolute", left: i * COL, top: 0,
                      width: 1, height: "100%",
                      background: i === 0 ? "rgba(255,72,0,0.3)" : "rgba(255,255,255,0.04)",
                    }} />
                  ))}

                  {/* Phase bars */}
                  {phases.map(({ key, start: s, end: e, single }) => {
                    const sTs = toTs(s), eTs = toTs(e || s);
                    const rS = clampTs(sTs || eTs);
                    const rE = clampTs(eTs || sTs);
                    const left = ((rS - start.getTime()) / DAY_MS) * COL;
                    const width = single ? 8 : Math.max(((rE - rS) / DAY_MS + 1) * COL, 6);
                    const isHov = hov?.row === ri && hov?.phase === key;
                    const { bar } = PHASE_COLORS[key];
                    return (
                      <div key={key}
                        onMouseEnter={() => setHov({ row: ri, phase: key })}
                        onMouseLeave={() => setHov(null)}
                        style={{
                          position: "absolute", left,
                          top: single ? 8 : 5,
                          width, height: single ? 8 : 14,
                          background: bar, borderRadius: single ? "50%" : 0,
                          opacity: isHov ? 1 : 0.75,
                          cursor: "default", transition: "opacity 0.1s",
                          zIndex: isHov ? 2 : 1,
                          boxShadow: isHov ? `0 0 0 2px ${bar}44` : "none",
                        }}
                      />
                    );
                  })}

                  {/* Tooltip */}
                  {hov?.row === ri && (() => {
                    const ph = phases.find(p => p.key === hov.phase);
                    if (!ph) return null;
                    const { label, bar } = PHASE_COLORS[hov.phase];
                    const sTs = toTs(ph.start), eTs = toTs(ph.end || ph.start);
                    const rS = clampTs(sTs || eTs);
                    const tipLeft = Math.min(((rS - start.getTime()) / DAY_MS) * COL, 30 * COL - 130);
                    const text = ph.single
                      ? `${label}: ${ph.start}`
                      : `${label}: ${ph.start || "?"} → ${ph.end || "?"}`;
                    return (
                      <div style={{
                        position: "absolute", top: -22, left: tipLeft,
                        background: "#E8E8E8", color: "#1E1E1E",
                        fontSize: 9, letterSpacing: "0.08em", padding: "3px 7px",
                        whiteSpace: "nowrap", pointerEvents: "none", zIndex: 10,
                      }}>{text}</div>
                    );
                  })()}
                </div>
              </div>
            );
          })}

          {/* Today line */}
          <div style={{
            position: "absolute", top: 0, bottom: 0, left: 160,
            width: 1, background: "rgba(255,72,0,0.35)", pointerEvents: "none",
          }} />
        </div>
      </div>
    </div>
  );
}

async function fetchTwoWeeksData() {
  const allPages = await queryAll(DB.projects);

  const now = new Date(); now.setHours(0,0,0,0);
  const windowEnd = new Date(now); windowEnd.setDate(now.getDate() + 29);

  const projects = [];
  for (const page of allPages) {
    const props = page.properties || {};
    const status = props.Status?.select?.name;
    if (status === "Delivered" || status === "Cancelled") continue;

    let name = "Untitled";
    for (const key of Object.keys(props)) {
      if (props[key]?.type === "title" && props[key].title?.[0]?.plain_text) {
        name = props[key].title[0].plain_text; break;
      }
    }

    const getRange = (...keywords) => {
      for (const key of Object.keys(props)) {
        const lk = key.toLowerCase();
        if (keywords.some(kw => lk.includes(kw)) && props[key]?.date) {
          return { start: props[key].date.start || null, end: props[key].date.end || null };
        }
      }
      return { start: null, end: null };
    };

    const design     = getRange("design");
    const production = getRange("production");
    const shipping   = getRange("shipping");
    const target     = getRange("target", "in-hands", "in hands", "inhand");

    projects.push({
      name, status,
      designStart: design.start, designEnd: design.end,
      productionStart: production.start, productionEnd: production.end,
      shippingStart: shipping.start, shippingEnd: shipping.end,
      targetDate: target.start,
    });
  }
  return { projects };
}


// ─── PROJECT BUBBLES ─────────────────────────────────────────────────────────
const STATUS_ORDER = ["Design","Waiting on Deposit","Waiting on Vendor","Awaiting PO","In Production","Quality Check","Shipping"];

function fmt(dateStr) {
  if (!dateStr) return null;
  const d = new Date(dateStr + "T00:00:00");
  return d.toLocaleDateString("en-US", { month: "short", day: "numeric" });
}

function ProjectCard({ project, color, onClose }) {
  const { projectName, status, vendorName, pos, designRange, productionRange, shippingRange, targetRange, qty } = project;

  const phases = [
    { label: "Design",     range: designRange,     color: C.orange },
    { label: "Production", range: productionRange, color: C.green },
    { label: "Shipping",   range: shippingRange,   color: "#1C5C8A" },
    { label: "Target",     range: targetRange,     color: "#888", single: true },
  ].filter(p => p.range?.start || p.range?.end);

  return (
    <div style={{
      position: "fixed", top: 0, left: 0, right: 0, bottom: 0,
      zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center",
    }} onClick={onClose}>
      <div style={{
        background: "#2D2D2D", border: `2px solid ${color}`,
        padding: "24px 28px", width: 340, maxWidth: "90vw",
        boxShadow: "0 8px 40px rgba(0,0,0,0.45)",
        borderRadius: 10,
        position: "relative",
      }} onClick={e => e.stopPropagation()}>
        {/* Close */}
        <button onClick={onClose} style={{
          position: "absolute", top: 10, right: 12,
          background: "none", border: "none", cursor: "pointer",
          fontSize: 16, color: "#888", lineHeight: 1,
        }}>×</button>

        {/* Status badge */}
        <div style={{
          display: "inline-block", padding: "2px 8px", marginBottom: 10,
          background: color, color: "#fff",
          fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", fontWeight: 600,
        }}>{status}</div>

        {/* Name */}
        <div style={{ fontSize: 14, fontWeight: 600, color: "#E8E8E8",
          letterSpacing: "0.02em", marginBottom: 4 }}>{projectName}</div>

        {/* Vendor + qty */}
        <div style={{ fontSize: 10, color: "#888", letterSpacing: "0.08em",
          textTransform: "uppercase", marginBottom: 16 }}>
          {vendorName}{qty != null ? ` · Qty ${qty.toLocaleString()}` : ""}
        </div>

        {/* Phases */}
        {phases.length > 0 && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontSize: 11, letterSpacing: "0.18em", color: "#888",
              textTransform: "uppercase", marginBottom: 8 }}>Timelines</div>
            {phases.map(({ label, range, color: pc, single }) => (
              <div key={label} style={{ display: "flex", alignItems: "center",
                gap: 8, marginBottom: 5 }}>
                <div style={{ width: 8, height: 8, background: pc, flexShrink: 0 }} />
                <span style={{ fontSize: 11, letterSpacing: "0.1em", color: "#AAA",
                  textTransform: "uppercase", width: 80, flexShrink: 0 }}>{label}</span>
                <span style={{ fontSize: 10, color: "#E8E8E8" }}>
                  {single
                    ? (fmt(range.start) || "—")
                    : `${fmt(range.start) || "?"} → ${fmt(range.end) || "?"}`}
                </span>
              </div>
            ))}
          </div>
        )}

        {/* POs */}
        {pos?.length > 0 && (
          <div>
            <div style={{ fontSize: 11, letterSpacing: "0.18em", color: "#888",
              textTransform: "uppercase", marginBottom: 8 }}>Purchase Orders</div>
            {pos.map((p, i) => (
              <div key={i} style={{ fontSize: 10, color: "#E8E8E8",
                letterSpacing: "0.04em", marginBottom: 3 }}>📎 {p}</div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

function ProjectBubbles({ projectsList }) {
  const [active, setActive] = React.useState(null); // project object

  if (!projectsList || projectsList.length === 0) return null;

  // Group by status in defined order
  const grouped = {};
  for (const p of projectsList) {
    if (!grouped[p.status]) grouped[p.status] = [];
    grouped[p.status].push(p);
  }
  const orderedStatuses = [
    ...STATUS_ORDER.filter(s => grouped[s]),
    ...Object.keys(grouped).filter(s => !STATUS_ORDER.includes(s)),
  ];

  return (
    <div>
      <div style={{ height: 1, background: "#333", margin: "24px 0 20px" }} />
      <div style={{ fontSize: 11, letterSpacing: "0.2em", color: "#888",
        textTransform: "uppercase", marginBottom: 20 }}>
        ALL ACTIVE PROJECTS
      </div>

      {orderedStatuses.map(status => {
        const projects = grouped[status];
        const statusColor = STATUS_COLORS[status] || "#8B7355";
        return (
          <div key={status} style={{ marginBottom: 18 }}>
            {/* Status label */}
            <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
              <div style={{ width: 6, height: 6, background: statusColor, flexShrink: 0 }} />
              <span style={{ fontSize: 11, letterSpacing: "0.14em", color: statusColor,
                textTransform: "uppercase", fontWeight: 600 }}>{status}</span>
            </div>
            {/* Bubbles */}
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, paddingLeft: 14 }}>
              {projects.map((p, i) => {
                const bubbleColor = BAR_COLORS[p.vendorColorIdx % BAR_COLORS.length];
                return (
                  <div
                    key={i}
                    onClick={() => setActive(p)}
                    style={{
                      padding: "7px 14px",
                      background: bubbleColor + "22",
                      border: `1px solid ${bubbleColor}`,
                      color: bubbleColor,
                      fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase",
                      cursor: "pointer", transition: "all 0.15s",
                      fontFamily: FONT,
                      userSelect: "none",
                    }}
                    onMouseEnter={e => {
                      e.currentTarget.style.background = bubbleColor + "44";
                      e.currentTarget.style.transform = "translateY(-1px)";
                    }}
                    onMouseLeave={e => {
                      e.currentTarget.style.background = bubbleColor + "22";
                      e.currentTarget.style.transform = "translateY(0)";
                    }}
                  >
                    {p.projectName}
                  </div>
                );
              })}
            </div>
          </div>
        );
      })}

      {/* Card overlay */}
      {active && (
        <ProjectCard
          project={active}
          color={BAR_COLORS[active.vendorColorIdx % BAR_COLORS.length]}
          onClose={() => setActive(null)}
        />
      )}
    </div>
  );
}

// ─── VISUALIZE HANDLER ───────────────────────────────────────────────────────
const EXCLUDED = ["Delivered", "Cancelled"];

async function fetchVisualization() {
  // Step 1: fetch ALL projects (paginated)
  const allPages = await queryAll(DB.projects);

  // Step 2: collect active projects and unique vendor IDs from relation fields
  const activeProjects = [];
  const vendorIdSet = new Set();

  for (const page of allPages) {
    const status = page.properties?.Status?.select?.name;
    if (!status || EXCLUDED.includes(status)) continue;

    // Find the relation field — try named keys, then any relation-type field
    let relIds = [];
    const props = page.properties || {};
    for (const key of ["Vendor", "vendor", "Vendors", "vendors", "Supplier", "supplier"]) {
      if (Array.isArray(props[key]?.relation) && props[key].relation.length > 0) {
        relIds = props[key].relation.map(r => r.id);
        break;
      }
    }
    if (relIds.length === 0) {
      for (const key of Object.keys(props)) {
        if (props[key]?.type === "relation" && Array.isArray(props[key].relation) && props[key].relation.length > 0) {
          relIds = props[key].relation.map(r => r.id);
          break;
        }
      }
    }

    // Get project name from title field
    let projectName = "Untitled";
    for (const key of Object.keys(props)) {
      if (props[key]?.type === "title" && props[key].title?.[0]?.plain_text) {
        projectName = props[key].title[0].plain_text;
        break;
      }
    }
    // Collect PO files
    let pos = [];
    const poField = props["POs"] || props["PO"] || props["Purchase Orders"] || props["Purchase Order"];
    if (poField?.files) {
      pos = poField.files.map(f => f.name || f.external?.url || f.file?.url || "PO").filter(Boolean);
    }
    // Collect timeline dates
    const getDate = (...keywords) => {
      for (const key of Object.keys(props)) {
        const lk = key.toLowerCase();
        if (keywords.some(kw => lk.includes(kw)) && props[key]?.date) {
          return { start: props[key].date.start || null, end: props[key].date.end || null };
        }
      }
      return { start: null, end: null };
    };
    const designRange     = getDate("design");
    const productionRange = getDate("production");
    const shippingRange   = getDate("shipping");
    const targetRange     = getDate("target", "in-hands", "in hands");
    const qty = (() => {
      for (const key of Object.keys(props)) {
        const lk = key.toLowerCase();
        if ((lk.includes("quantity") || lk.includes("qty")) && props[key]?.number != null)
          return props[key].number;
      }
      return null;
    })();
    activeProjects.push({ status, vendorId: relIds[0] || null, projectName, pos,
      designRange, productionRange, shippingRange, targetRange, qty });
    if (relIds[0]) vendorIdSet.add(relIds[0]);
  }

  // Step 3: fetch each unique vendor page directly by ID — bypasses all ID matching issues
  const vendorNames = {};
  await Promise.all([...vendorIdSet].map(async (id) => {
    try {
      const res = await fetch(`${WORKER_URL}/page/${id}`);
      const page = await res.json();
      const name = page.properties?.Name?.title?.[0]?.plain_text
                || page.properties?.name?.title?.[0]?.plain_text
                || Object.values(page.properties || {}).find(p => p.type === "title")?.title?.[0]?.plain_text
                || "Unknown";
      vendorNames[id] = name;
    } catch {
      vendorNames[id] = "Unknown";
    }
  }));

  // Step 4: count statuses and vendor distribution, collecting project names
  const statusCounts = {};
  const statusProjects = {};
  const vendorCounts = {};
  const vendorProjects = {};
  for (const { status, vendorId, projectName, pos, designRange, productionRange, shippingRange, targetRange, qty } of activeProjects) {
    statusCounts[status] = (statusCounts[status] || 0) + 1;
    if (!statusProjects[status]) statusProjects[status] = [];
    statusProjects[status].push({ name: projectName, pos, designRange, productionRange, shippingRange, targetRange, qty, status });

    const vName = vendorId ? (vendorNames[vendorId] || "Unknown") : "No Vendor";
    vendorCounts[vName] = (vendorCounts[vName] || 0) + 1;
    if (!vendorProjects[vName]) vendorProjects[vName] = [];
    vendorProjects[vName].push(projectName);
  }

  const chartData = Object.entries(statusCounts)
    .map(([status, count]) => ({ status, count, projects: statusProjects[status] || [] }))
    .sort((a, b) => b.count - a.count);

  const vendorData = Object.entries(vendorCounts)
    .map(([vendor, count]) => ({ vendor, count, projects: vendorProjects[vendor] || [] }))
    .sort((a, b) => b.count - a.count);

  const total = chartData.reduce((s, d) => s + d.count, 0);

  // Build vendor -> bar color index map (matches VendorBar ordering)
  const vendorColorIdx = {};
  vendorData.forEach(({ vendor }, i) => { vendorColorIdx[vendor] = i; });

  // Build full project list with vendor name + color
  const projectsList = activeProjects.map(p => {
    const vName = p.vendorId ? (vendorNames[p.vendorId] || "Unknown") : "No Vendor";
    return { ...p, vendorName: vName, vendorColorIdx: vendorColorIdx[vName] ?? 0 };
  });

  return { chartData, total, vendorData, projectsList };
}

// ─── PO ANALYSIS FETCH ───────────────────────────────────────────────────────
async function fetchPOAnalysis() {
  // Step 1: get all active projects that have PO files attached
  const allPages = await queryAll(DB.projects);
  const projectsWithPOs = [];

  for (const page of allPages) {
    const props = page.properties || {};
    const status = props.Status?.select?.name;
    if (!status || ["Delivered", "Cancelled"].includes(status)) continue;

    // Get project name
    let projectName = "Untitled";
    for (const key of Object.keys(props)) {
      if (props[key]?.type === "title" && props[key].title?.[0]?.plain_text) {
        projectName = props[key].title[0].plain_text;
        break;
      }
    }

    // Get vendor name from relation (best effort — just use ID if no name yet)
    let vendorId = null;
    for (const key of ["Vendor", "vendor", "Vendors", "vendors"]) {
      if (Array.isArray(props[key]?.relation) && props[key].relation.length > 0) {
        vendorId = props[key].relation[0].id;
        break;
      }
    }

    // Find PO file fields
    const poField = props["POs"] || props["PO"] || props["Purchase Orders"] || props["Purchase Order"];
    const files = poField?.files || [];
    const pdfFiles = files.filter(f => {
      const name = (f.name || "").toLowerCase();
      const url = f.file?.url || f.external?.url || "";
      return name.endsWith(".pdf") || url.includes(".pdf");
    });

    if (pdfFiles.length > 0) {
      projectsWithPOs.push({ projectName, status, vendorId, pageId: page.id, pdfFiles });
    }
  }

  if (projectsWithPOs.length === 0) {
    return { projects: [], noPos: true };
  }

  // Steps 2 + 3 run in parallel — PDF fetching and vendor resolution are independent
  const MAX_POS = 12;
  const toProcess = projectsWithPOs.slice(0, MAX_POS);
  const vendorIds = [...new Set(toProcess.map(p => p.vendorId).filter(Boolean))];

  const [projectsWithBase64, vendorNames] = await Promise.all([
    // Step 2: fetch all PDFs concurrently
    Promise.all(toProcess.map(async (proj) => {
      const file = proj.pdfFiles[0];
      const fileUrl = file.file?.url || file.external?.url;
      if (!fileUrl) return { ...proj, base64: null, error: "No URL found" };
      try {
        const res = await fetch(`${WORKER_URL}/fetch-file`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ url: fileUrl }),
        });
        const data = await res.json();
        if (!res.ok || data.error) {
          const errMsg = data.error || `HTTP ${res.status}`;
          console.error(`[PO fetch-file] ${proj.projectName}:`, errMsg);
          return { ...proj, base64: null, error: `Fetch failed: ${errMsg}` };
        }
        console.log(`[PO fetch-file] ${proj.projectName}: OK (${Math.round(data.base64?.length * 0.75 / 1024)}kb)`);
        return { ...proj, base64: data.base64, fileName: file.name };
      } catch (err) {
        return { ...proj, base64: null, error: `Exception: ${err.message}` };
      }
    })),
    // Step 3: resolve vendor names concurrently
    (async () => {
      const names = {};
      await Promise.all(vendorIds.map(async (id) => {
        try {
          const res = await fetch(`${WORKER_URL}/page/${id}`);
          const page = await res.json();
          names[id] = Object.values(page.properties || {})
            .find(p => p.type === "title")?.title?.[0]?.plain_text || "Unknown";
        } catch { names[id] = "Unknown"; }
      }));
      return names;
    })(),
  ]);

  // Step 4: send all fetchable PDFs to Claude in one call for extraction
  const validPDFs = projectsWithBase64.filter(p => p.base64);
  const failedProjects = projectsWithBase64
    .filter(p => !p.base64)
    .map(p => ({ projectName: p.projectName, status: p.status,
      vendor: vendorNames[p.vendorId] || null, skuLines: [], error: p.error }));

  let extractedProjects = [];

  if (validPDFs.length > 0) {
    // Process in batches of 4, all batches run in parallel
    const BATCH_SIZE = 4;
    const batches = [];
    for (let i = 0; i < validPDFs.length; i += BATCH_SIZE) {
      batches.push(validPDFs.slice(i, i + BATCH_SIZE));
    }

    const callBatch = async (batch, batchIdx) => {
      const userContent = [
        ...batch.map((proj, i) => ([
          { type: "text", text: `PO ${i + 1}: Project "${proj.projectName}" (Status: ${proj.status}, File: ${proj.fileName || "PO.pdf"})` },
          { type: "document", source: { type: "base64", media_type: "application/pdf", data: proj.base64 } },
        ])).flat(),
        { type: "text", text: `For each PO above, extract every line item and return a JSON array (no markdown, just raw JSON):
[{"projectName":"exact name","skuLines":[{"sku":"SKU-123","description":"Product name","qty":500}]}]
Numbers only for qty. Empty skuLines array if no SKUs found.` },
      ];
      const response = await fetch(ANTHROPIC_API, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-haiku-4-5-20251001",
          max_tokens: 2048,
          messages: [{ role: "user", content: userContent }],
        }),
      });
      const result = await response.json();
      if (!response.ok) {
        if (response.status === 429) throw new Error("429");
        console.error(`[PO batch ${batchIdx}] API ${response.status}:`, JSON.stringify(result));
        const errMsg = result?.error?.message || `HTTP ${response.status}`;
        return batch.map(proj => ({ projectName: proj.projectName, status: proj.status, vendor: vendorNames[proj.vendorId] || null, skuLines: [], error: String(errMsg).slice(0, 120) }));
      }
      const text = (result.content || []).filter(b => b.type === "text").map(b => b.text).join("");
      console.log(`[PO batch ${batchIdx} stop_reason]`, result.stop_reason);
      try {
        const jsonMatch = text.match(/\[[\s\S]*\]/);
        if (!jsonMatch) throw new Error("No JSON array found");
        const parsed = JSON.parse(jsonMatch[0]);
        console.log(`[PO batch ${batchIdx}] parsed ${parsed.length} projects`);
        return parsed.map(ep => {
          const proj = batch.find(p => p.projectName === ep.projectName) || {};
          return {
            projectName: ep.projectName,
            status: proj.status || "",
            vendor: vendorNames[proj.vendorId] || null,
            skuLines: (ep.skuLines || []).map(l => ({ sku: l.sku || "", description: l.description || "", qty: Number(l.qty) || 0 })),
          };
        });
      } catch (parseErr) {
        console.error(`[PO batch ${batchIdx}] parse error:`, parseErr.message);
        return batch.map(proj => ({ projectName: proj.projectName, status: proj.status, vendor: vendorNames[proj.vendorId] || null, skuLines: [], error: "Could not parse response" }));
      }
    };

    // All batches fire simultaneously
    const batchResults = await Promise.all(batches.map((batch, i) => callBatch(batch, i + 1)));
    extractedProjects = batchResults.flat();
  }

  return {
    projects: [...extractedProjects, ...failedProjects],
    skipped: projectsWithPOs.length - toProcess.length,
  };
}






// ─── TIMELINE FETCH ───────────────────────────────────────────────────────────
async function fetchTimelineData() {
  const allPages = await queryAll(DB.projects);
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const sixMonths = new Date(today);
  sixMonths.setMonth(sixMonths.getMonth() + 6);

  const events = [];

  for (const page of allPages) {
    const props = page.properties || {};
    const status = props.Status?.select?.name;
    if (["Delivered", "Cancelled"].includes(status)) continue;

    let projectName = "Untitled";
    for (const v of Object.values(props)) {
      if (v.type === "title" && v.title?.[0]?.plain_text) {
        projectName = v.title[0].plain_text;
        break;
      }
    }

    // Dynamically detect all date fields — picks up any new dates added to Notion automatically
    for (const [fieldName, prop] of Object.entries(props)) {
      if (prop.type !== "date" || !prop.date?.start) continue;

      // Start date
      const startRaw = prop.date.start;
      const startD = new Date(startRaw + "T00:00:00");
      if (startD >= today && startD <= sixMonths) {
        const label = prop.date.end ? fieldName + " (Start)" : fieldName;
        events.push({ date: startD, dateStr: startRaw, projectName, pageId: page.id, label, fieldName, status });
      }

      // End date (only if distinct from start)
      if (prop.date.end && prop.date.end !== prop.date.start) {
        const endRaw = prop.date.end;
        const endD = new Date(endRaw + "T00:00:00");
        if (endD >= today && endD <= sixMonths) {
          events.push({ date: endD, dateStr: endRaw, projectName, pageId: page.id, label: fieldName + " (End)", fieldName, status });
        }
      }
    }
  }

  // Sort chronologically
  events.sort((a, b) => a.date - b.date);
  return events;
}

// ─── COMMENT HELPERS ──────────────────────────────────────────────────────────
async function fetchPageComments(pageId) {
  const res = await fetch(`${WORKER_URL}/comments/${pageId}`);
  if (!res.ok) return [];
  const data = await res.json();
  return data.results || [];
}

async function postComment(pageId, text) {
  const res = await fetch(`${WORKER_URL}/comments`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      parent: { page_id: pageId },
      rich_text: [{ type: "text", text: { content: text } }],
    }),
  });
  if (!res.ok) throw new Error("Failed to post comment");
  return await res.json();
}

// Fetch comments for all unique pageIds in parallel, return { [pageId]: comments[] }
async function fetchCommentMap(events) {
  const pageIds = [...new Set(events.map(e => e.pageId).filter(Boolean))];
  const entries = await Promise.all(
    pageIds.map(async (id) => {
      const comments = await fetchPageComments(id);
      return [id, comments];
    })
  );
  return Object.fromEntries(entries);
}

// ─── INVENTORY STATUS ─────────────────────────────────────────────────────────

// Fetch SKU DB and return a map: skuName → { siteFields: { fieldName: qty } }
async function fetchSiteInventory() {
  const pages = await queryAll(DB.skus);
  const skuMap = {}; // keyed by normalized SKU string
  const siteFieldNames = new Set();

  for (const page of pages) {
    const props = page.properties || {};

    // Get the title field (File Tag or whatever it's named)
    let skuName = "";
    for (const v of Object.values(props)) {
      if (v.type === "title" && v.title?.[0]?.plain_text) {
        skuName = v.title[0].plain_text.trim();
        break;
      }
    }
    if (!skuName) continue;

    // Collect all number fields as site inventory columns
    // Always add the field name to siteFieldNames (even if this record has null),
    // so every column appears even when some SKUs have no value for it.
    const siteFields = {};
    for (const [key, val] of Object.entries(props)) {
      if (val.type === "number") {
        siteFieldNames.add(key); // register column regardless of value
        if (val.number !== null && val.number !== undefined) {
          siteFields[key] = val.number;
        }
      }
    }

    skuMap[skuName.toUpperCase()] = { skuName, siteFields, pageId: page.id };
  }

  return { skuMap, siteFieldNames: [...siteFieldNames].sort() };
}

async function fetchInventoryStatus() {
  // Run PO analysis and SKU DB fetch in parallel
  const [poReport, { skuMap, siteFieldNames }] = await Promise.all([
    fetchPOAnalysis(),
    fetchSiteInventory(),
  ]);

  // Build a unified SKU index
  // For each SKU seen in POs, find the site inventory record
  const skuIndex = {}; // key: normalized SKU string

  // Seed from site inventory
  for (const [normKey, entry] of Object.entries(skuMap)) {
    skuIndex[normKey] = {
      skuName: entry.skuName,
      siteFields: entry.siteFields,
      poQty: 0,       // incoming from POs
      poProjects: [], // which projects are ordering it
    };
  }

  // Add PO data
  for (const proj of poReport.projects || []) {
    for (const line of proj.skuLines || []) {
      const normSku = (line.sku || "").toUpperCase().trim();
      if (!normSku) continue;

      if (!skuIndex[normSku]) {
        // SKU from PO not found in site inventory DB — add it with no inventory
        skuIndex[normSku] = {
          skuName: line.sku,
          siteFields: {},
          poQty: 0,
          poProjects: [],
        };
      }
      skuIndex[normSku].poQty += line.qty || 0;
      skuIndex[normSku].poProjects.push({
        projectName: proj.projectName,
        status: proj.status,
        qty: line.qty,
      });
    }
  }

  // Only return SKUs that have data (PO qty or any site inventory > 0)
  const rows = Object.values(skuIndex).filter(r =>
    r.poQty > 0 || Object.values(r.siteFields).some(v => v > 0)
  );

  // Sort: SKUs with both PO + inventory first, then PO-only, then inventory-only
  rows.sort((a, b) => {
    const aHasPO = a.poQty > 0, bHasPO = b.poQty > 0;
    const aHasSite = Object.values(a.siteFields).some(v => v > 0);
    const bHasSite = Object.values(b.siteFields).some(v => v > 0);
    const aScore = (aHasPO ? 2 : 0) + (aHasSite ? 1 : 0);
    const bScore = (bHasPO ? 2 : 0) + (bHasSite ? 1 : 0);
    return bScore - aScore || a.skuName.localeCompare(b.skuName);
  });

  return { rows, siteFieldNames, poSkipped: poReport.skipped || 0 };
}

// ─── INVENTORY STATUS COMPONENT ───────────────────────────────────────────────
function InventoryStatusReport({ data }) {
  const [expandedSku, setExpandedSku] = React.useState(null);
  const { rows = [], siteFieldNames = [] } = data;

  // Detect which site fields contain OR / CA / HEMP in their name
  // Show all number fields but highlight the known ones
  const fmt = (n) => n != null ? Number(n).toLocaleString() : "—";

  const colW = siteFieldNames.length > 0
    ? Math.floor(60 / siteFieldNames.length) + "%"
    : "20%";

  if (rows.length === 0) {
    return (
      <div style={{ fontFamily: FONT,
        fontSize: 11, color: "#888", padding: "12px 0" }}>
        No inventory data found. Make sure POs are attached to active projects
        and the SKU database has inventory quantities.
      </div>
    );
  }

  const gridCols = `180px 100px ${siteFieldNames.map(() => "1fr").join(" ")}`;

  return (
    <div style={{ fontFamily: FONT }}>
      {/* Header */}
      <div style={{ fontSize: 11, letterSpacing: "0.22em", color: "#888",
        textTransform: "uppercase", marginBottom: 20 }}>
        Inventory Status — {rows.length} SKU{rows.length !== 1 ? "s" : ""}
      </div>

      {/* Legend */}
      <div style={{ display: "flex", gap: 20, marginBottom: 16 }}>
        {[
          { color: C.green, label: "Incoming (PO)" },
          { color: "#1C5C8A", label: "On-Site Inventory" },
        ].map(({ color, label }) => (
          <div key={label} style={{ display: "flex", alignItems: "center", gap: 6 }}>
            <div style={{ width: 8, height: 8, background: color }} />
            <span style={{ fontSize: 10, letterSpacing: "0.12em",
              textTransform: "uppercase", color: "#888" }}>{label}</span>
          </div>
        ))}
      </div>

      {/* Column Headers */}
      <div style={{ display: "grid", gridTemplateColumns: gridCols,
        padding: "6px 12px", background: "#1A1A1A",
        borderBottom: `1px solid #333`, borderTop: `1px solid #333` }}>
        <div style={{ fontSize: 10, letterSpacing: "0.16em", color: "#888",
          textTransform: "uppercase" }}>SKU</div>
        <div style={{ fontSize: 10, letterSpacing: "0.16em", color: C.green,
          textTransform: "uppercase" }}>Incoming (PO)</div>
        {siteFieldNames.map(name => (
          <div key={name} style={{ fontSize: 10, letterSpacing: "0.16em", color: "#1C5C8A",
            textTransform: "uppercase" }}>
            {name}
          </div>
        ))}
      </div>

      {/* Rows */}
      {rows.map((row, i) => {
        const isOpen = expandedSku === i;
        const hasPO = row.poQty > 0;
        const hasSite = Object.values(row.siteFields).some(v => v > 0);
        const totalOnSite = siteFieldNames.reduce((s, f) => s + (row.siteFields[f] || 0), 0);

        return (
          <div key={i} style={{ borderBottom: `1px solid #2A2A2A` }}>
            <div
              onClick={() => hasPO ? setExpandedSku(isOpen ? null : i) : null}
              style={{
                display: "grid", gridTemplateColumns: gridCols,
                padding: "8px 12px", alignItems: "center",
                background: i % 2 === 0 ? "#222222" : "#252525",
                cursor: hasPO ? "pointer" : "default",
              }}
            >
              {/* SKU name */}
              <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                <span style={{ fontSize: 10, color: C.orange,
                  letterSpacing: "0.06em", fontWeight: 600 }}>{row.skuName}</span>
                {hasPO && (
                  <span style={{ fontSize: 10, color: "#888" }}>
                    {isOpen ? "▲" : "▼"}
                  </span>
                )}
              </div>

              {/* PO qty */}
              <div style={{
                fontSize: 11, fontWeight: hasPO ? 600 : 400,
                color: hasPO ? C.green : "#444",
              }}>
                {hasPO ? `+${fmt(row.poQty)}` : "—"}
              </div>

              {/* Site inventory columns */}
              {siteFieldNames.map(name => {
                const qty = row.siteFields[name] || 0;
                return (
                  <div key={name} style={{
                    fontSize: 11, fontWeight: qty > 0 ? 600 : 400,
                    color: qty > 0 ? "#1C5C8A" : "#444",
                  }}>
                    {qty > 0 ? fmt(qty) : "—"}
                  </div>
                );
              })}
            </div>

            {/* Expanded: PO breakdown by project */}
            {isOpen && hasPO && (
              <div style={{ background: "#1A1A1A", borderTop: `1px solid #333` }}>
                <div style={{ padding: "4px 12px 4px 24px",
                  fontSize: 10, letterSpacing: "0.14em", color: "#888",
                  textTransform: "uppercase", borderBottom: `1px solid #333` }}>
                  Incoming by Project
                </div>
                {row.poProjects.map((pp, j) => {
                  const sc = {
                    "In Production": C.green, "Shipping": "#1C5C8A",
                    "Design": C.orange, "Awaiting PO": "#FFC97A",
                    "Quality Check": "#5BAD6F",
                  }[pp.status] || "#888";
                  return (
                    <div key={j} style={{ display: "flex", alignItems: "center",
                      justifyContent: "space-between", padding: "5px 12px 5px 24px",
                      borderBottom: j < row.poProjects.length - 1 ? `1px solid #333` : "none" }}>
                      <span style={{ fontSize: 10, color: "#AAA",
                        letterSpacing: "0.04em" }}>{pp.projectName}</span>
                      <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                        <span style={{ fontSize: 10, textTransform: "uppercase",
                          letterSpacing: "0.1em", color: sc }}>{pp.status}</span>
                        <span style={{ fontSize: 11, fontWeight: 600,
                          color: C.green }}>+{fmt(pp.qty)}</span>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        );
      })}

      {data.poSkipped > 0 && (
        <div style={{ marginTop: 10, fontSize: 11, color: "#888", letterSpacing: "0.08em" }}>
          {data.poSkipped} additional project{data.poSkipped !== 1 ? "s" : ""} with POs not shown (cap reached).
        </div>
      )}
    </div>
  );
}

// ─── INLINE REPORT VIEW ──────────────────────────────────────────────────────
function ReportView({ vizData, twoWeeksData, poData, weekSummary, generatedAt }) {
  const { chartData = [], total = 0, vendorData = [], projectsList = [] } = vizData;
  const poProjects = poData.projects || [];

  const handlePrint = () => {
    // Inject print styles that isolate only the report
    const id = "pm-print-style";
    if (!document.getElementById(id)) {
      const style = document.createElement("style");
      style.id = id;
      style.textContent = `
        @media print {
          body > * { display: none !important; }
          #pm-report-root { display: block !important; position: static !important; }
          .pm-report-print-btn { display: none !important; }
          #pm-report-root * { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
        }
      `;
      document.head.appendChild(style);
    }
    window.print();
  };

  const S = {
    wrap: { fontFamily: FONT, background: "#1E1E1E", padding: "0 0 32px" },
    reportHeader: {
      display: "flex", justifyContent: "space-between", alignItems: "flex-end",
      borderBottom: `2px solid #333`, paddingBottom: 16, marginBottom: 24,
    },
    reportTitle: { fontSize: 15, letterSpacing: "0.12em", fontWeight: 500, textTransform: "uppercase", color: "#E8E8E8" },
    reportSub: { fontSize: 11, letterSpacing: "0.2em", color: "#888", textTransform: "uppercase", marginTop: 4 },
    reportDate: { fontSize: 11, letterSpacing: "0.14em", color: "#888", textAlign: "right", textTransform: "uppercase" },
    printBtn: {
      display: "inline-block", marginBottom: 20, padding: "8px 20px",
      background: C.orange, color: "#fff", border: "none", cursor: "pointer",
      fontFamily: "inherit", fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase",
    },
    section: { background: "#2D2D2D", padding: "24px 20px", marginBottom: 16, border: `1px solid #363636` },
    sectionTitle: { fontSize: 11, letterSpacing: "0.22em", color: "#888", textTransform: "uppercase", marginBottom: 18 },
    divider: { height: 1, background: "#333", margin: "20px 0" },
    subsectionTitle: { fontSize: 11, letterSpacing: "0.18em", color: "#888", textTransform: "uppercase", marginBottom: 12 },
  };

  return (
    <div id="pm-report-root" style={S.wrap}>
      {/* Header */}
      <div style={S.reportHeader}>
        <div>
          <div style={S.reportTitle}>Production Report</div>
          <div style={S.reportSub}>Notion · Shipping Timeline</div>
        </div>
        <div style={S.reportDate}>{generatedAt}</div>
      </div>



      {/* Section 1: Weekly summary */}
      <div style={S.section}>
        <div style={S.sectionTitle}>THIS WEEK'S SUMMARY</div>
        <div style={{ fontSize: 11, lineHeight: 1.8, color: "#E8E8E8", letterSpacing: "0.03em" }}>
          {weekSummary}
        </div>
      </div>

      {/* Section 2: Status breakdown */}
      <div style={S.section}>
        <div style={S.sectionTitle}>ACTIVE PROJECTS — STATUS BREAKDOWN</div>
        <PieChart chartData={chartData} total={total} />
        <div style={S.divider} />
        <div style={S.subsectionTitle}>BY VENDOR</div>
        <VendorBar vendorData={vendorData} />
        <ProjectBubbles projectsList={projectsList} />
      </div>

      {/* Section 3: Next 30 days */}
      <div style={S.section}>
        <TwoWeekCalendar projects={twoWeeksData.projects || []} />
      </div>

      {/* Section 4: PO Analysis */}
      <div style={S.section}>
        <div style={S.sectionTitle}>
          PRODUCTION PO ANALYSIS — {poProjects.length} PROJECT{poProjects.length !== 1 ? "S" : ""} WITH PURCHASE ORDERS
        </div>
        {poProjects.length > 0
          ? <POAnalysisReport report={poData} />
          : <div style={{ fontSize: 10, color: "#888", letterSpacing: "0.1em", textTransform: "uppercase" }}>No PO data available.</div>
        }
      </div>
    </div>
  );
}


// ─── BULK CSV HANDLER ─────────────────────────────────────────────────────────
// Bypasses the agentic loop entirely for CSV bulk ops.
// 1 Claude call to plan → direct Worker writes → summary
async function runBulkCSV({ csvText, filename, instruction, dbId, onProgress, abortRef }) {
  const sleep = (ms) => new Promise(r => setTimeout(r, ms));

  // Step 1: query the target DB to get schema + existing records
  onProgress("querying notion");
  const allPages = await queryAll(dbId);
  if (abortRef.current) throw new Error("ABORTED");

  // Build a compact schema snapshot from first page's properties
  const schemaExample = allPages.length > 0
    ? Object.entries(allPages[0].properties || {}).map(([k, v]) => `${k} (${v.type})`).join(", ")
    : "unknown schema";

  // Build a compact existing-records index for matching
  const existingIndex = allPages.map(p => {
    const props = p.properties || {};
    let title = "";
    for (const v of Object.values(props)) {
      if (v.type === "title" && v.title?.[0]?.plain_text) { title = v.title[0].plain_text; break; }
    }
    // Grab any text/number fields that might be SKU identifiers
    const skuField = Object.entries(props).find(([k]) => k.toLowerCase().includes("sku"));
    const sku = skuField ? (skuField[1].rich_text?.[0]?.plain_text || skuField[1].title?.[0]?.plain_text || "") : "";
    return { id: p.id, title, sku };
  });

  // Step 2: Single Claude call — produce JSON operation plan, no tools
  onProgress("planning operations");
  const planPrompt = `You are a Notion database assistant. Produce a JSON operation plan for the following task.

DATABASE: ${dbId}
SCHEMA (property name → type): ${schemaExample}

EXISTING RECORDS (id, title, sku):
${JSON.stringify(existingIndex, null, 2)}

CSV FILE (${filename}):
${csvText.slice(0, 30000)}

INSTRUCTION: ${instruction}

Respond with ONLY a valid JSON array. No markdown, no explanation. Each element:
{ "action": "update" | "create", "page_id": "<id if update>", "properties": { <Notion property object> }, "note": "<what you're doing>" }

Rules:
- Match existing records by SKU or title (case-insensitive). If matched → "update" with page_id. If no match → "create".
- Use EXACT property names from the schema above.
- Property format examples:
  Title:   {"Name": {"title": [{"text": {"content": "value"}}]}}
  Number:  {"Quantity": {"number": 42}}
  Text:    {"Notes": {"rich_text": [{"text": {"content": "value"}}]}}
  Select:  {"Status": {"select": {"name": "Active"}}}
- Skip rows that are headers, empty, or totals rows (no SKU value).
- Include every valid data row.`;

  let planData;
  for (let attempt = 0; attempt <= 3; attempt++) {
    if (abortRef.current) throw new Error("ABORTED");
    const res = await fetch(ANTHROPIC_API, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ model: MODEL, max_tokens: 8192, messages: [{ role: "user", content: planPrompt }] }),
    });
    planData = await res.json();
    if (res.status !== 429) break;
    if (attempt === 3) throw new Error("429");
    await sleep(8000 * Math.pow(2, attempt));
  }

  const planText = (planData.content || []).filter(b => b.type === "text").map(b => b.text).join("");
  let ops;
  try {
    const cleaned = planText.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```\s*$/i, "").trim();
    ops = JSON.parse(cleaned);
  } catch {
    throw new Error("Claude returned an invalid plan. Try again or simplify your instruction.");
  }

  if (!Array.isArray(ops) || ops.length === 0) throw new Error("No operations planned.");

  // Step 3: Execute all ops directly via Worker in parallel batches of 8
  const BATCH = 8;
  let updated = 0, created = 0, failed = 0;
  const errors = [];

  for (let i = 0; i < ops.length; i += BATCH) {
    if (abortRef.current) throw new Error("ABORTED");
    const batch = ops.slice(i, i + BATCH);
    onProgress(`writing ${i + 1}–${Math.min(i + BATCH, ops.length)} of ${ops.length}`);

    await Promise.all(batch.map(async (op) => {
      try {
        if (op.action === "update" && op.page_id) {
          await callWorker("update_page", { page_id: op.page_id, properties: op.properties });
          updated++;
        } else if (op.action === "create") {
          await callWorker("create_page", { database_id: dbId, properties: op.properties });
          created++;
        }
      } catch (err) {
        failed++;
        errors.push(`${op.note || op.action}: ${err.message}`);
      }
    }));

    // Small pause between batches to respect Notion rate limits
    if (i + BATCH < ops.length) await sleep(400);
  }

  let summary = `Bulk operation complete on ${filename}.\n`;
  if (updated) summary += `• ${updated} record${updated !== 1 ? "s" : ""} updated\n`;
  if (created) summary += `• ${created} record${created !== 1 ? "s" : ""} created\n`;
  if (failed)  summary += `• ${failed} failed — ${errors.slice(0, 3).join("; ")}${errors.length > 3 ? "…" : ""}`;
  return summary.trim();
}

// ─── AGENTIC LOOP ─────────────────────────────────────────────────────────────
async function runAgent(messages, onToolCall, abortRef, abortControllerRef, systemPrompt, {
  model = MODEL,
  maxTokens = 2048,
  tools = PM_TOOLS,
  callWorkerFn = null,   // optional override — defaults to global callWorker
} = {}) {
  const execTool = callWorkerFn || callWorker;
  let history = [...messages];
  const MAX_ITERATIONS = 12;
  let iterations = 0;
  const sleep = (ms) => new Promise(r => setTimeout(r, ms));

  while (true) {
    if (abortRef && abortRef.current) throw new Error("ABORTED");
    if (++iterations > MAX_ITERATIONS) {
      throw new Error("Agent exceeded max iterations — possible tool loop. Try rephrasing your request.");
    }

    let response, data;
    for (let attempt = 0; attempt <= 4; attempt++) {
      const controller = new AbortController();
      if (abortControllerRef) abortControllerRef.current = controller;
      try {
        response = await fetch(ANTHROPIC_API, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            model,
            max_tokens: maxTokens,
            system: systemPrompt || buildSystemPrompt(DB, "pm"),
            tools,
            messages: history,
          }),
          signal: controller.signal,
        });
      } catch (fetchErr) {
        if (fetchErr.name === "AbortError" || (abortRef && abortRef.current)) throw new Error("ABORTED");
        throw fetchErr;
      }
      data = await response.json();
      if (response.status !== 429) break;
      if (attempt === 4) throw new Error("429");
      const wait = Math.min(6000 * Math.pow(2, attempt), 60000);
      console.log("[Agent] 429, waiting " + (wait / 1000) + "s");
      await sleep(wait);
    }

    if (!response.ok) {
      if (response.status === 401) throw new Error("401");
      if (response.status === 500) throw new Error("500");
      throw new Error(response.status.toString());
    }

    history.push({ role: "assistant", content: data.content });

    if (data.stop_reason === "end_turn") {
      const text = data.content.filter(b => b.type === "text").map(b => b.text).join("");
      return { text, history: messages.concat([{ role: "assistant", content: [{ type: "text", text }] }]) };
    }

    if (data.stop_reason === "tool_use") {
      const toolUseBlocks = data.content.filter(b => b.type === "tool_use");
      toolUseBlocks.forEach(b => onToolCall(b.name, b.input));
      // Run all tool calls in parallel
      const toolResults = await Promise.all(toolUseBlocks.map(async block => {
        let result;
        try { result = await execTool(block.name, block.input); }
        catch (err) { result = { error: err.message }; }
        return { type: "tool_result", tool_use_id: block.id, content: JSON.stringify(result) };
      }));
      history.push({ role: "user", content: toolResults });
      continue;
    }
    break;
  }
  return { text: "No response generated.", history };
}

// ─── MARKDOWN RENDERER ────────────────────────────────────────────────────────
function renderMarkdown(text) {
  const lines = text.split("\n");
  const elements = [];
  let tableBuffer = [];
  let inTable = false;
  let key = 0;

  const flushTable = () => {
    if (tableBuffer.length < 2) {
      tableBuffer.forEach((l) => elements.push(<p key={key++} style={S.p}>{l}</p>));
      tableBuffer = [];
      return;
    }
    const headers = tableBuffer[0].split("|").map((c) => c.trim()).filter(Boolean);
    const rows = tableBuffer.slice(2).map((r) => r.split("|").map((c) => c.trim()).filter(Boolean));
    elements.push(
      <div key={key++} style={S.tableWrap}>
        <table style={S.table}>
          <thead><tr>{headers.map((h, i) => <th key={i} style={S.th}>{h}</th>)}</tr></thead>
          <tbody>
            {rows.map((row, i) => (
              <tr key={i} style={i % 2 === 0 ? S.tr : S.trAlt}>
                {row.map((cell, j) => <td key={j} style={S.td}>{cell}</td>)}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
    tableBuffer = [];
  };

  for (const line of lines) {
    if (line.startsWith("|")) { inTable = true; tableBuffer.push(line); continue; }
    if (inTable) { flushTable(); inTable = false; }

    if (line.startsWith("### "))      elements.push(<h3 key={key++} style={S.h3}>{line.slice(4)}</h3>);
    else if (line.startsWith("## ")) elements.push(<h2 key={key++} style={S.h2}>{line.slice(3)}</h2>);
    else if (line.startsWith("# "))  elements.push(<h1 key={key++} style={S.h1}>{line.slice(2)}</h1>);
    else if (line.startsWith("- ") || line.startsWith("* "))
      elements.push(<div key={key++} style={S.li}><span style={S.bullet}>—</span><span>{inlineMd(line.slice(2))}</span></div>);
    else if (line.match(/^\d+\. /)) {
      const num = line.match(/^(\d+)\. /)[1];
      elements.push(<div key={key++} style={S.li}><span style={S.num}>{num}.</span><span>{inlineMd(line.replace(/^\d+\. /, ""))}</span></div>);
    }
    else if (line === "" || line === "---") elements.push(<div key={key++} style={line === "---" ? S.hr : S.spacer} />);
    else elements.push(<p key={key++} style={S.p}>{inlineMd(line)}</p>);
  }
  if (inTable) flushTable();
  return elements;
}

function inlineMd(text) {
  return text.split(/(\*\*[^*]+\*\*|`[^`]+`)/g).map((part, i) => {
    if (part.startsWith("**") && part.endsWith("**")) return <strong key={i} style={{ fontWeight: 600 }}>{part.slice(2, -2)}</strong>;
    if (part.startsWith("`") && part.endsWith("`")) return <code key={i} style={S.code}>{part.slice(1, -1)}</code>;
    return part;
  });
}

const TOOL_LABELS = {
  query_database: "querying notion",
  get_page:       "reading record",
  create_page:    "creating entry",
  update_page:    "updating entry",
};

// ─── RESPONSIVE HOOK ──────────────────────────────────────────────────────────
function useWindowSize() {
  const [size, setSize] = React.useState({ w: window.innerWidth, h: window.innerHeight });
  React.useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight });
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);
  return size;
}
// Breakpoints: mobile < 640, tablet 640–1023, desktop 1024+
const BP = { mobile: 640, tablet: 1024 };

// ─── DESIGN TOKENS ────────────────────────────────────────────────────────────
// Wasabi × Claude: warm washi-paper base, wasabi green accent, precise mono type
// Aesthetic: hyper-minimalist retro-future — solar punk × Japanese craft × Nordic restraint
const C = {
  // ── Content areas: warm cream ──────────────────────────────────────────────
  bg:         "#F4EFE6",      // warm cream
  surface:    "#ECE6DC",      // card surface
  surfaceAlt: "#E4DDD3",      // deeper surface
  border:     "#D6CCBC",      // warm stone border
  border2:    "#C8BDB0",      // deeper border
  text:       "#1A1812",      // warm near-black
  textMid:    "#5A5048",      // mid tone
  muted:      "#9A8E82",      // muted warm gray
  white:      "#FBF8F3",      // near white
  // ── Wasabi green (status / phases only) ────────────────────────────────────
  accent:     "#7DC143",      // wasabi green
  accentDim:  "#619932",      // deeper green
  accentPale: "#E6F5D5",      // pale green tint
  green:      "#2A6B38",      // status green
  // ── Orange — primary UI accent ─────────────────────────────────────────────
  orange:     "#FF4800",      // vivid orange
  orangeDim:  "#D93C00",      // darker orange
  orangePale: "#FFF0E8",      // pale orange tint
  // ── Chrome: dark grey ──────────────────────────────────────────────────────
  dark:       "#181818",      // near-black chrome
  darkSurf:   "#222222",      // lifted surface
  darkSurf2:  "#2A2A2A",      // hover surface
  darkBorder: "#333333",      // dark border
  darkMuted:  "#888888",      // muted on dark
  darkText:   "#F0F0F0",      // near-white
  edgeLine:   "#2E2E2E",      // chrome/content separator
};

// ─── DESIGN SYSTEM TOKENS ─────────────────────────────────────────────────────
const FONT = "'Outfit','DM Sans',sans-serif";
const MONO = "'DM Mono','Courier New',monospace"; // ONLY for <code> blocks
const RADIUS = { sm: 4, md: 6, lg: 8, xl: 12, pill: 999 };
const SHADOW = {
  card:      "0 1px 3px rgba(0,0,0,0.06), 0 1px 2px rgba(0,0,0,0.04)",
  cardHover: "0 4px 12px rgba(0,0,0,0.08), 0 2px 4px rgba(0,0,0,0.04)",
  dropdown:  "0 8px 32px rgba(0,0,0,0.18), 0 2px 8px rgba(0,0,0,0.10)",
};

const S = {
  app: {
    display: "flex", flexDirection: "column", height: "100vh",
    background: "#1E1E1E",
    fontFamily: FONT,
    color: "#E8E8E8", overflow: "hidden",
  },
  // Header
  header: {
    display: "flex", alignItems: "center", justifyContent: "space-between",
    padding: "0 28px", height: 52,
    borderBottom: `1px solid ${C.darkBorder}`,
    background: C.dark,
    flexShrink: 0,
  },
  headerLeft: { display: "flex", alignItems: "center", gap: 10 },
  logoMark: {
    width: 32, height: 32,
    background: C.accent,
    display: "flex", alignItems: "center", justifyContent: "center",
    fontSize: 11, fontWeight: 700, color: "#fff",
    letterSpacing: "0.05em",
  },
  headerTitle: {
    fontSize: 13, fontWeight: 500, letterSpacing: "0.16em",
    color: C.darkText, textTransform: "uppercase",
  },
  headerMeta: {
    fontSize: 11, letterSpacing: "0.1em", color: C.darkMuted,
    textTransform: "uppercase",
  },
  statusPill: {
    display: "flex", alignItems: "center", gap: 6,
    fontSize: 11, letterSpacing: "0.12em", color: C.green,
    textTransform: "uppercase",
  },
  statusDot: {
    width: 7, height: 7, borderRadius: "50%",
    background: C.green, animation: "blink 2.4s ease-in-out infinite",
  },
  // Messages area
  messages: {
    flex: 1, overflowY: "auto",
    padding: "32px 0 16px",
    display: "flex", flexDirection: "column",
  },
  // Welcome screen
  welcome: {
    display: "flex", flexDirection: "column", alignItems: "center",
    padding: "48px 24px 32px", gap: 0,
  },
  welcomeGlyph: {
    fontSize: 14, letterSpacing: "0.5em", color: C.accent,
    marginBottom: 44,
  },
  welcomeTitle: {
    fontSize: 22, fontWeight: 600, letterSpacing: "0.01em",
    fontFamily: FONT,
    color: "#E8E8E8", marginBottom: 6,
  },
  welcomeSub: {
    fontSize: 13, letterSpacing: "0.01em", color: "#888",
    fontFamily: FONT, fontWeight: 400,
    marginBottom: 40,
  },
  presets: {
    display: "flex", gap: 8, flexWrap: "wrap", justifyContent: "center",
    maxWidth: 600,
  },
  presetBtn: (hover, isViz, isFilled) => ({
    padding: "10px 20px",
    background: hover ? C.accentDim : isFilled ? C.accent : "#2D2D2D",
    border: `1px solid ${hover ? C.accentDim : isViz || isFilled ? C.accent : "#444"}`,
    color: hover ? "#fff" : isFilled ? "#fff" : isViz ? C.accent : "#AAA",
    fontSize: 12, letterSpacing: "0.04em",
    borderRadius: 999,
    fontFamily: FONT,
    fontWeight: 500,
    cursor: "pointer",
    transition: "all 0.15s ease",
    outline: "none",
    boxShadow: hover
      ? "0 1px 0 rgba(255,255,255,0.05) inset, 0 2px 6px rgba(0,0,0,0.3)"
      : "0 1px 3px rgba(0,0,0,0.2)",
  }),
  // Choice option buttons (inline in assistant messages)
  choiceBtn: (hover, selected) => ({
    padding: "10px 18px",
    background: selected ? C.accent : hover ? C.accent + "22" : "#2D2D2D",
    border: `1px solid ${selected ? C.accent : hover ? C.accent : "#444"}`,
    color: selected ? "#fff" : hover ? C.accent : "#AAA",
    fontSize: 13, letterSpacing: "0.02em",
    borderRadius: 999,
    fontFamily: FONT,
    fontWeight: 500,
    cursor: selected ? "default" : "pointer",
    transition: "all 0.12s ease",
    outline: "none",
    textAlign: "left",
    display: "block", width: "100%",
  }),
  choiceWrap: {
    display: "flex", flexDirection: "column", gap: 8,
    marginTop: 14, maxWidth: 440,
  },
  // Message rows — Claude style centered layout
  msgOuter: (isUser, isMob) => ({
    width: "100%",
    display: "flex",
    justifyContent: "center",
    padding: isMob ? "5px 12px" : "6px 24px",
  }),
  msgInner: (isUser, isMob) => ({
    width: "100%",
    maxWidth: isMob ? "100%" : 680,
    display: "flex",
    flexDirection: "row",
    justifyContent: isUser ? "flex-end" : "flex-start",
    gap: isMob ? 8 : 12,
    alignItems: "flex-start",
  }),
  avatarWrap: {
    width: 32, height: 32, flexShrink: 0, marginTop: 2,
    background: C.accent, borderRadius: 10,
    display: "flex", alignItems: "center", justifyContent: "center",
    fontSize: 10, fontWeight: 700, color: "#fff", letterSpacing: "0.06em",
    fontFamily: FONT,
  },
  bubbleUser: {
    maxWidth: "78%", padding: "11px 18px",
    background: "#2D2D2D",
    border: "1px solid #363636",
    fontSize: 13, lineHeight: 1.75, color: "#E8E8E8",
    borderRadius: 18,
    fontFamily: FONT,
  },
  bubbleAssistant: {
    maxWidth: "78%", padding: "11px 16px",
    background: "transparent",
    fontSize: 13, lineHeight: 1.75, color: "#E8E8E8",
    borderRadius: 18,
    fontFamily: FONT,
  },
  // Tool status
  toolOuter: {
    display: "flex", justifyContent: "center", padding: "3px 24px",
  },
  toolInner: {
    width: "100%", maxWidth: 680,
    paddingLeft: 40,
  },
  toolTag: {
    display: "inline-flex", alignItems: "center", gap: 6,
    fontSize: 11, letterSpacing: "0.1em", color: C.accent,
    textTransform: "uppercase", fontFamily: FONT, fontWeight: 500,
  },
  spinnerSpan: { animation: "spin 1.2s linear infinite", display: "inline-block", fontSize: 13 },
  // Thinking dots
  thinkOuter: {
    display: "flex", justifyContent: "center", padding: "8px 24px",
  },
  thinkInner: {
    width: "100%", maxWidth: 680,
    display: "flex", gap: 12, alignItems: "flex-start",
  },
  thinkDots: {
    display: "flex", gap: 4, alignItems: "center",
    padding: "11px 0", marginTop: 2,
  },
  dot: (i) => ({
    width: 4, height: 4, borderRadius: "50%",
    background: "#888",
    animation: `bounce 1.2s ease-in-out ${i * 0.18}s infinite`,
  }),
  // Input
  inputArea: {
    background: "transparent",
    padding: "0 16px 20px",
    display: "flex", justifyContent: "center",
    flexShrink: 0,
  },
  inputWrap: {
    width: "100%", maxWidth: 680,
    display: "flex", flexDirection: "column", gap: 8,
    alignItems: "center",
  },
  inputBox: {
    display: "flex", alignItems: "flex-end", gap: 10,
    background: C.dark,
    border: "none",
    borderRadius: 999,
    padding: "10px 16px",
    boxShadow: "0 4px 24px rgba(0,0,0,0.22)",
    transition: "box-shadow 0.15s",
  },
  textarea: {
    flex: 1, background: "transparent", border: "none", outline: "none",
    color: C.darkText, fontFamily: FONT,
    fontSize: 13, lineHeight: 1.6, resize: "none",
    maxHeight: 140, minHeight: 24,
  },
  sendBtn: (active) => ({
    width: 36, height: 36, border: "none", borderRadius: "50%",
    cursor: active ? "pointer" : "default",
    background: active ? C.accent : C.darkBorder,
    color: active ? "#fff" : C.darkMuted,
    display: "flex", alignItems: "center", justifyContent: "center",
    fontSize: 16, flexShrink: 0,
    transition: "all 0.15s",
    outline: "none",

  }),
  hint: {
    fontSize: 11, color: "#666", letterSpacing: "0.1em",
    textTransform: "uppercase", textAlign: "center",
    marginTop: 8,
  },
  // Markdown
  h1: { fontSize: 17, fontWeight: 600, color: "#E8E8E8", margin: "16px 0 8px", letterSpacing: "0.02em" },
  h2: { fontSize: 15, fontWeight: 600, color: "#E8E8E8", margin: "14px 0 5px", letterSpacing: "0.04em" },
  h3: { fontSize: 12, fontWeight: 600, color: C.accent, margin: "10px 0 4px", letterSpacing: "0.04em", textTransform: "uppercase", fontFamily: FONT },
  p:  { margin: "4px 0", fontSize: 13, lineHeight: 1.8 },
  li: { display: "flex", gap: 10, margin: "4px 0", fontSize: 13, lineHeight: 1.8, alignItems: "flex-start" },
  bullet: { color: C.accent, flexShrink: 0, lineHeight: 1.8, fontWeight: 500 },
  num:    { color: C.accent, flexShrink: 0, minWidth: 20, lineHeight: 1.8 },
  code: {
    background: "#2A2A2A", border: "1px solid #333",
    padding: "2px 6px", fontSize: 12, color: C.accent,
    fontFamily: MONO,
  },
  hr:       { borderTop: "1px solid #333", margin: "14px 0" },
  spacer:   { height: 6 },
  tableWrap: { overflowX: "auto", margin: "10px 0" },
  table:    { borderCollapse: "collapse", width: "100%", fontSize: 12 },
  th: {
    padding: "6px 14px", textAlign: "left",
    borderBottom: "1px solid #444",
    color: C.accent, fontWeight: 600, letterSpacing: "0.1em",
    textTransform: "uppercase", fontSize: 10, whiteSpace: "nowrap",
  },
  tr:    { background: "transparent" },
  trAlt: { background: "#252525" },
  td: {
    padding: "6px 14px", borderBottom: "1px solid #333",
    color: "#E8E8E8", fontSize: 12,
  },
};

// ─── TIMELINE VIEW COMPONENT ─────────────────────────────────────────────────
// Color palette — auto-assigned by field name so new Notion date fields get a color automatically
const TIMELINE_PALETTE = [
  { color: "#8B6FBE", bg: "#F0EBF8" },
  { color: "#2A6B38", bg: "#E6F4E9" },
  { color: "#1C5C8A", bg: "#E3EFF8" },
  { color: "#C47A1A", bg: "#FDF3E3" },
  { color: "#A0303A", bg: "#FAE8EA" },
  { color: "#2A7A7A", bg: "#E3F5F5" },
  { color: "#6B5A2A", bg: "#F5F0E3" },
];
// Warm palette for GCal events — oranges, ambers, ochres, and browns
const GCAL_PALETTE = [
  { color: "#D4620A", bg: "#FDF0E8" }, // burnt orange
  { color: "#B8860B", bg: "#FBF5DC" }, // dark goldenrod
  { color: "#C17F24", bg: "#FDF3E0" }, // amber
  { color: "#A65C00", bg: "#FAF0E0" }, // deep orange-brown
  { color: "#CC8800", bg: "#FFF8DC" }, // golden yellow
  { color: "#8B5E00", bg: "#F5EDD8" }, // warm brown
  { color: "#D4882A", bg: "#FEF4E5" }, // warm ochre
];
const ORANGE_KEYWORDS = ["in-hands", "in hands", "inhands", "delivery", "deliver"];
const _colorCache = {};
function getMilestoneStyle(fieldName) {
  const key = fieldName.replace(/ \(Start\)$| \(End\)$/, "");
  const isEnd = fieldName.endsWith("(End)");
  if (!_colorCache[key]) {
    const lower = key.toLowerCase();
    if (ORANGE_KEYWORDS.some(k => lower.includes(k))) {
      _colorCache[key] = { color: C.orange, bg: "#FFE8DF" };
    } else {
      let h = 0;
      for (let i = 0; i < key.length; i++) h = (h * 31 + key.charCodeAt(i)) & 0xFFFFFF;
      _colorCache[key] = TIMELINE_PALETTE[Math.abs(h) % TIMELINE_PALETTE.length];
    }
  }
  const { color, bg } = _colorCache[key];
  return { color: isEnd ? color + "BB" : color, bg };
}

function TimelineView({ events, loading, onRefresh, commentMap, onSelectProject }) {
  const { useState: us, useRef: ur, useEffect: ue } = React;
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const MONTHS = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  const MONTHS_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const DAYS = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];

  // ── Search state ──────────────────────────────────────────────────────────
  const [query,           setQuery]           = us("");
  const [highlightedName, setHighlightedName] = us(null);  // committed search
  const [showDropdown,    setShowDropdown]    = us(false);
  const searchRef = ur(null);
  const dropdownRef = ur(null);

  // All unique project names from events
  const allProjectNames = React.useMemo(() => {
    if (!events) return [];
    return [...new Set(events.map(e => e.projectName))].sort((a, b) => a.localeCompare(b));
  }, [events]);

  // Suggestions: names matching current query
  const suggestions = query.trim().length > 0
    ? allProjectNames.filter(n => n.toLowerCase().includes(query.trim().toLowerCase()))
    : [];

  // Close dropdown on outside click
  ue(() => {
    const handler = (e) => {
      if (searchRef.current && !searchRef.current.contains(e.target)) {
        setShowDropdown(false);
      }
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, []);

  const commitSearch = (name) => {
    setHighlightedName(name);
    setQuery(name);
    setShowDropdown(false);
  };

  const clearSearch = () => {
    setQuery("");
    setHighlightedName(null);
    setShowDropdown(false);
    if (searchRef.current) searchRef.current.querySelector("input")?.focus();
  };

  // Group events by date string, preserve sort order
  const buildRows = () => {
    if (!events || events.length === 0) return [];
    const map = {};
    const order = [];
    for (const ev of events) {
      if (!map[ev.dateStr]) { map[ev.dateStr] = { date: ev.date, dateStr: ev.dateStr, events: [] }; order.push(ev.dateStr); }
      map[ev.dateStr].events.push(ev);
    }
    return order.map(k => map[k]);
  };

  const rows = buildRows();
  const isSearchActive = !!highlightedName;

  // Assign alternating sides — each date row flips, regardless of month
  // side 0 = event on RIGHT, side 1 = event on LEFT
  let sideCounter = 0;

  return (
    <div
      style={{ background: "#1E1E1E", display: "flex", flexDirection: "column", flex: 1, minHeight: 0, overflowY: "auto", paddingBottom: 80 }}
      onClick={e => {
        if (!isSearchActive) return;
        if (e.target.closest("button, a, input, [data-event-card]")) return;
        clearSearch();
      }}
    >
      {/* ── Title row (sticky, scrolls with header stack) ── */}
      <div style={{
        position: "sticky", top: 0, zIndex: 51,
        background: "#1E1E1E", borderBottom: "1px solid #333",
      }}>
        <div style={{ maxWidth: 800, margin: "0 auto", padding: "14px 32px" }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
            <div>
              <div style={{ fontSize: 11, letterSpacing: "0.22em", color: "#888", textTransform: "uppercase", marginBottom: 3 }}>Next 6 Months</div>
              <div style={{ fontSize: 14, fontWeight: 600, letterSpacing: "0.06em", textTransform: "uppercase", color: "#E8E8E8" }}>Production Timeline</div>
            </div>
            <button onClick={onRefresh} style={{
              background: "none", border: "1px solid #333", padding: "6px 14px",
              fontFamily: FONT, fontSize: 11,
              letterSpacing: "0.14em", textTransform: "uppercase", color: "#888", cursor: "pointer",
            }}
              onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
              onMouseLeave={e => { e.currentTarget.style.borderColor = "#333"; e.currentTarget.style.color = "#888"; }}
            >↺ Refresh</button>
          </div>
        </div>
      </div>

      {/* ── Sticky search bar (stacks below title) ── */}
      <div style={{
        position: "sticky", top: 62, zIndex: 50,
        background: "#1E1E1E", borderBottom: "1px solid #333",
        boxShadow: "0 2px 8px rgba(0,0,0,0.25)",
      }}>
        <div style={{ maxWidth: 800, margin: "0 auto", padding: "10px 32px" }}>
        {/* ── Search bar ── */}
        <div ref={searchRef} style={{ position: "relative" }}>
          <div style={{
            display: "flex", alignItems: "center",
            border: `1.5px solid ${isSearchActive ? C.accent : "#333"}`,
            background: "#2A2A2A", transition: "border-color 0.15s",
          }}>
            {/* Search icon */}
            <svg width="14" height="14" viewBox="0 0 20 20" fill="none" stroke={isSearchActive ? C.accent : "#888"}
              strokeWidth="2" style={{ flexShrink: 0, marginLeft: 12 }}>
              <circle cx="8.5" cy="8.5" r="5.5"/><path d="M15 15l-3.5-3.5"/>
            </svg>
            <input
              value={query}
              onChange={e => { setQuery(e.target.value); setShowDropdown(true); if (!e.target.value.trim()) { setHighlightedName(null); } }}
              onFocus={() => setShowDropdown(true)}
              onKeyDown={e => {
                if (e.key === "Enter") {
                  if (suggestions.length === 1) commitSearch(suggestions[0]);
                  else if (suggestions.length > 0) commitSearch(suggestions[0]);
                  else if (allProjectNames.find(n => n.toLowerCase() === query.toLowerCase())) commitSearch(allProjectNames.find(n => n.toLowerCase() === query.toLowerCase()));
                }
                if (e.key === "Escape") clearSearch();
              }}
              placeholder="Search projects…"
              style={{
                flex: 1, border: "none", outline: "none", padding: "9px 10px",
                fontFamily: FONT, fontSize: 11,
                background: "transparent", color: "#E8E8E8", letterSpacing: "0.04em",
              }}
            />
            {query && (
              <button onClick={clearSearch} style={{
                background: "none", border: "none", cursor: "pointer",
                padding: "0 12px", color: isSearchActive ? C.accent : "#888",
                fontSize: 16, lineHeight: 1, flexShrink: 0,
              }}>×</button>
            )}
            {isSearchActive && (
              <div style={{
                padding: "3px 10px", marginRight: 8, background: "rgba(125,193,67,0.15)",
                fontSize: 10, letterSpacing: "0.16em", textTransform: "uppercase",
                color: C.accent, fontWeight: 700, flexShrink: 0,
              }}>Filtering</div>
            )}
          </div>

          {/* Autocomplete dropdown */}
          {showDropdown && suggestions.length > 0 && (
            <div ref={dropdownRef} style={{
              position: "absolute", top: "100%", left: 0, right: 0, zIndex: 100,
              background: "#2A2A2A", border: "1px solid #333",
              borderTop: "none", maxHeight: 220, overflowY: "auto",
              boxShadow: "0 4px 16px rgba(0,0,0,0.35)",
            }}>
              {suggestions.map((name, i) => {
                const lower = name.toLowerCase();
                const q = query.trim().toLowerCase();
                const idx = lower.indexOf(q);
                const before = name.slice(0, idx);
                const match  = name.slice(idx, idx + q.length);
                const after  = name.slice(idx + q.length);
                return (
                  <div key={i}
                    onMouseDown={e => { e.preventDefault(); commitSearch(name); }}
                    style={{
                      padding: "9px 14px", cursor: "pointer",
                      fontFamily: FONT,
                      fontSize: 11, color: "#E8E8E8", letterSpacing: "0.04em",
                      borderBottom: i < suggestions.length - 1 ? "1px solid #333" : "none",
                      transition: "background 0.1s",
                    }}
                    onMouseEnter={e => e.currentTarget.style.background = "#333"}
                    onMouseLeave={e => e.currentTarget.style.background = "transparent"}
                  >
                    {before}<span style={{ color: C.accent, fontWeight: 700 }}>{match}</span>{after}
                  </div>
                );
              })}
            </div>
          )}
        </div>{/* end searchRef */}
        </div>{/* end maxWidth */}
      </div>{/* end sticky search bar */}


      {/* ── Loading / empty states ── */}
      {loading && (
        <div style={{ textAlign: "center", padding: "60px 0", fontSize: 11,
          letterSpacing: "0.16em", textTransform: "uppercase", color: "#888" }}>
          <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block", marginRight: 10 }}>◆</span>
          Loading timeline…
        </div>
      )}
      {!loading && events && events.length === 0 && (
        <div style={{ textAlign: "center", padding: "60px 0", fontSize: 11,
          letterSpacing: "0.16em", textTransform: "uppercase", color: "#888" }}>
          No milestones in the next 6 months.
        </div>
      )}

      {/* ── Timeline ── */}
      {!loading && rows.length > 0 && (() => {
        // Track current month for dividers
        let lastMonth = null;
        const nodes = [];

        // TODAY node first
        nodes.push({ type: "today", key: "today" });

        for (let ri = 0; ri < rows.length; ri++) {
          const row = rows[ri];
          const month = `${row.date.getFullYear()}-${row.date.getMonth()}`;
          if (month !== lastMonth) {
            lastMonth = month;
            nodes.push({ type: "month", label: `${MONTHS[row.date.getMonth()]} ${row.date.getFullYear()}`, key: "month-" + month });
          }
          const side = sideCounter % 2; // 0=right, 1=left
          sideCounter++;
          nodes.push({ type: "event", row, side, key: row.dateStr });
        }

        return (
          <div style={{ position: "relative", maxWidth: 800, margin: "0 auto", padding: "0 32px" }}>
            {/* Continuous vertical spine */}
            <div style={{
              position: "absolute", left: "50%", top: 0, bottom: 0,
              width: 2, background: C.accent, transform: "translateX(-50%)", zIndex: 0,
            }} />

            {nodes.map((node) => {
              if (node.type === "today") {
                return (
                  <div key="today" style={{ position: "relative", display: "flex", alignItems: "center", justifyContent: "center", padding: "8px 0 4px", zIndex: 1 }}>
                    {/* Dot */}
                    <div style={{
                      width: 16, height: 16, borderRadius: "50%",
                      background: C.accent, border: `3px solid ${C.accent}`,
                      zIndex: 2, flexShrink: 0,
                      boxShadow: "0 0 0 4px rgba(125,193,67,0.25)",
                    }} />
                    {/* TODAY pill */}
                    <div style={{
                      position: "absolute", left: "50%", transform: "translateX(calc(-50%))",
                      top: "50%", marginTop: 14,
                      background: C.accent, color: "#fff",
                      fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                      padding: "3px 12px", fontWeight: 700,
                      whiteSpace: "nowrap",
                    }}>
                      Today · {DAYS[today.getDay()]} {MONTHS_SHORT[today.getMonth()]} {today.getDate()}
                    </div>
                  </div>
                );
              }

              if (node.type === "month") {
                return (
                  <div key={node.key} style={{ position: "relative", display: "flex", alignItems: "center", justifyContent: "center", padding: "36px 0 8px", zIndex: 1 }}>
                    <div style={{
                      background: "#1E1E1E", padding: "0 16px",
                      fontSize: 11, letterSpacing: "0.22em", textTransform: "uppercase",
                      color: "#AAA", fontWeight: 600, borderTop: "1px solid #333",
                      paddingTop: 6,
                    }}>{node.label}</div>
                  </div>
                );
              }

              // Event node
              const { row, side } = node;
              const d = row.date;
              const dateLabel = (
                <div style={{ textAlign: side === 0 ? "right" : "left" }}>
                  <div style={{ fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: "#888" }}>{DAYS[d.getDay()]}</div>
                  <div style={{ fontSize: 26, fontWeight: 700, color: "#E8E8E8", lineHeight: 1, letterSpacing: "-0.01em" }}>{d.getDate()}</div>
                  <div style={{ fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: "#888" }}>{MONTHS_SHORT[d.getMonth()]}</div>
                </div>
              );

              const eventCards = (
                <div style={{ display: "flex", flexDirection: "column", gap: 6, alignItems: side === 0 ? "flex-start" : "flex-end" }}>
                  {row.events.map((ev, ei) => {
                    const ms = getMilestoneStyle(ev.label);
                    const isEnd = ev.label.endsWith("(End)");
                    const isStart = ev.label.endsWith("(Start)");
                    const baseField = ev.fieldName || ev.label.replace(/ \(Start\)$| \(End\)$/, "");
                    const hasComments = commentMap && commentMap[ev.pageId] && commentMap[ev.pageId].length > 0;
                    const commentCount = hasComments ? commentMap[ev.pageId].length : 0;
                    // Comment icon — outside the arrow banner, on the far side (away from spine)
                    const commentIcon = hasComments && (
                      <div title={`${commentCount} comment${commentCount > 1 ? "s" : ""}`} style={{
                        display: "flex", alignItems: "center", gap: 3,
                        color: C.accent, flexShrink: 0,
                      }}>
                        <svg width="13" height="13" viewBox="0 0 20 20" fill="currentColor">
                          <path d="M2 5a2 2 0 012-2h12a2 2 0 012 2v8a2 2 0 01-2 2H6l-4 4V5z"/>
                        </svg>
                        <span style={{ fontSize: 10, fontWeight: 700, letterSpacing: "0.06em" }}>{commentCount}</span>
                      </div>
                    );
                    const isHighlighted = !isSearchActive || ev.projectName === highlightedName;
                    const isDimmed      = isSearchActive && ev.projectName !== highlightedName;
                    return (
                      <div key={ei} data-event-card style={{
                        display: "flex", flexDirection: "column", gap: 3,
                        alignItems: side === 0 ? "flex-start" : "flex-end",
                        opacity: isDimmed ? 0.2 : 1,
                        transition: "opacity 0.25s",
                        pointerEvents: "auto",
                      }}>
                        {/* Banner row: comment icon on far side of banner */}
                        <div style={{ display: "flex", alignItems: "center", gap: 7,
                          flexDirection: side === 0 ? "row" : "row-reverse" }}>
                          {/* Main clickable card */}
                          <div
                            onClick={() => {
                              if (isSearchActive && !isHighlighted) {
                                // Clicking a dimmed item clears the search
                                clearSearch();
                              } else {
                                onSelectProject && onSelectProject({
                                  pageId: ev.pageId, projectName: ev.projectName,
                                  status: ev.status, label: ev.label, baseField,
                                  dateStr: ev.dateStr, comments: commentMap?.[ev.pageId] || [],
                                });
                              }
                            }}
                            style={{
                              background: ms.color, color: "#fff",
                              padding: "0 16px", height: 34,
                              borderRadius: 17,
                              display: "flex", alignItems: "center", gap: 8,
                              maxWidth: 280, cursor: "pointer",
                              transition: "filter 0.15s",
                              boxShadow: "0 2px 8px rgba(0,0,0,0.35)",
                              // Ring around highlighted items when search is active
                              ...(isHighlighted && isSearchActive ? {
                                outline: `2.5px solid ${C.accent}`,
                                outlineOffset: 2,
                              } : {}),
                            }}
                            onMouseEnter={e => { if (!isDimmed) e.currentTarget.style.filter = "brightness(1.12)"; }}
                            onMouseLeave={e => e.currentTarget.style.filter = "none"}
                          >
                            <span style={{
                              fontSize: 9, letterSpacing: "0.16em", fontWeight: 700,
                              textTransform: "uppercase", opacity: 0.85,
                              background: "rgba(0,0,0,0.18)", padding: "2px 5px", flexShrink: 0,
                            }}>
                              {isEnd ? "END" : isStart ? "START" : "DATE"}
                            </span>
                            <span style={{ fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase", fontWeight: 600, flexShrink: 0 }}>
                              {baseField}
                            </span>
                          </div>
                          {commentIcon}
                        </div>
                        {/* Project name below */}
                        <div style={{
                          fontSize: 10, color: "#AAA", letterSpacing: "0.04em",
                          paddingLeft: side === 0 ? 10 : 0,
                          paddingRight: side === 1 ? 10 : 0,
                          maxWidth: 260,
                        }}>
                          {ev.projectName}
                          {ev.status && <span style={{ fontSize: 10, color: "#666", letterSpacing: "0.1em", textTransform: "uppercase", marginLeft: 8 }}>{ev.status}</span>}
                        </div>
                      </div>
                    );
                  })}
                </div>
              );

              return (
                <div key={node.key} style={{
                  position: "relative", display: "flex", alignItems: "center",
                  padding: "18px 0", gap: 0, zIndex: 1,
                }}>
                  {/* Left half */}
                  <div style={{ flex: 1, display: "flex", justifyContent: "flex-end", paddingRight: 24 }}>
                    {side === 1 ? eventCards : dateLabel}
                  </div>

                  {/* Center dot */}
                  <div style={{
                    width: 14, height: 14, borderRadius: "50%", flexShrink: 0,
                    background: "#1E1E1E", border: `2.5px solid ${C.accent}`,
                    zIndex: 2,
                    // Horizontal arm
                    boxShadow: side === 0
                      ? "6px 0 0 0 #333, 7px 0 0 0 #333"
                      : "-6px 0 0 0 #333, -7px 0 0 0 #333",
                  }} />

                  {/* Right half */}
                  <div style={{ flex: 1, paddingLeft: 24 }}>
                    {side === 0 ? eventCards : dateLabel}
                  </div>
                </div>
              );
            })}
          </div>
        );
      })()}
    </div>
  );
}

// ─── PROJECT DETAIL MODAL// ─── PROJECT DETAIL MODAL ────────────────────────────────────────────────────
function ProjectModal({ project, onClose, onCommentPosted }) {
  const { useState: us, useEffect: ue, useRef: ur, useCallback: uc } = React;

  // ── State ──────────────────────────────────────────────────────────────────
  const [tab,          setTab]          = us("details");   // "details" | "comments"
  const [pageData,     setPageData]     = us(null);        // raw Notion page
  const [loading,      setLoading]      = us(true);
  const [fields,       setFields]       = us({});          // { [fieldName]: currentValue }
  const [saving,       setSaving]       = us({});          // { [fieldName]: "saving"|"saved"|"error" }
  const [commentText,  setCommentText]  = us("");
  const [posting,      setPosting]      = us(false);
  const [comments,     setComments]     = us(project.comments || []);
  const [commentErr,   setCommentErr]   = us(null);
  const commentRef = ur(null);
  const [relationNames, setRelationNames]  = us({});  // { [fieldName]: [{ id, name }] }
  const [modalPoFiles,  setModalPoFiles]   = us([]); // [{ name, mimeType, base64, status, id?, error? }]
  // ── Line Items state ──────────────────────────────────────────────────────
  // ── Line Items state ──────────────────────────────────────────────────────
  const [lineItems,      setLineItems]    = us(null);   // null = not loaded
  const [liLoading,      setLiLoading]    = us(false);
  const [liError,        setLiError]      = us(null);
  const [liEdit,         setLiEdit]       = us(null);   // null | "new" | row obj
  const [liForm,         setLiForm]       = us({});
  const [liSaving,       setLiSaving]     = us(false);
  const [liSaveErr,      setLiSaveErr]    = us(null);
  const [skuSearch,      setSkuSearch]    = us("");
  const [skuResults,     setSkuResults]   = us([]);
  const [skuSearching,   setSkuSearching] = us(false);
  const [skuPicked,      setSkuPicked]    = us(null);   // { id, name, productCode, fileTag }

  // ── Schema ─────────────────────────────────────────────────────────────────
  const STATUS_OPTS   = ["Design","Waiting on Deposit","Waiting on Vendor","Awaiting PO","In Production","Quality Check","Shipping","Delivered","Cancelled","Paused"];
  const PRIORITY_OPTS = ["R&D","High","Medium","Low"];

  // ── Load page on open ──────────────────────────────────────────────────────
  ue(() => {
    setLoading(true);
    Promise.all([
      fetch(`${WORKER_URL}/page/${project.pageId}`).then(r => r.json()),
      fetchPageComments(project.pageId),
    ]).then(async ([page, cmts]) => {
      setPageData(page);
      setComments(cmts);
      // Extract editable fields into flat state
      const p = page.properties || {};
      const extract = (prop) => {
        if (!prop) return "";
        if (prop.type === "title")      return (prop.title || []).map(t => t.plain_text).join("");
        if (prop.type === "rich_text")  return (prop.rich_text || []).map(t => t.plain_text).join("");
        if (prop.type === "select")     return prop.select?.name || "";
        if (prop.type === "number")     return prop.number ?? "";
        if (prop.type === "date")       return { start: prop.date?.start || "", end: prop.date?.end || "" };
        return "";
      };
      setFields({
        "Project Name":         extract(p["Project Name"]),
        "Status":               extract(p["Status"]),
        "Priority":             extract(p["Priority"]),
        "Quantity":             extract(p["Quantity"]),
        "Notes":                extract(p["Notes"]),
        "Tracking Numbers":     extract(p["Tracking Numbers"]),
        "Project ID by PO":     extract(p["Project ID by PO"]),
        "Design Timeline":      extract(p["Design Timeline"]),
        "Production Timeline":  extract(p["Production Timeline"]),
        "Shipping Timeline":    extract(p["Shipping Timeline"]),
        "Target In-Hands Date": extract(p["Target In-Hands Date"]),
        "Actual In-Hands Date": extract(p["Actual In-Hands Date"]),
      });
      setLoading(false);

      // Resolve relation field names in parallel
      const relFields = Object.entries(page.properties || {})
        .filter(([, v]) => v.type === "relation" && v.relation?.length > 0);
      if (relFields.length > 0) {
        const resolved = {};
        await Promise.all(relFields.map(async ([fieldName, v]) => {
          const names = await Promise.all(
            v.relation.map(async ({ id }) => {
              try {
                const r = await fetch(`${WORKER_URL}/page/${id}`).then(x => x.json());
                const title = Object.values(r.properties || {}).find(p => p.type === "title");
                const name = (title?.title || []).map(t => t.plain_text).join("").trim() || id;
                return { id, name };
              } catch { return { id, name: id }; }
            })
          );
          resolved[fieldName] = names;
        }));
        setRelationNames(resolved);
      }
    }).catch(() => setLoading(false));
  }, [project.pageId]);

  // Escape to close
  ue(() => {
    const h = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", h);
    return () => window.removeEventListener("keydown", h);
  }, [onClose]);

  // ── Build Notion PATCH payload for a single field ──────────────────────────
  const buildPatch = (name, value) => {
    if (name === "Project Name")
      return { "Project Name": { title: [{ text: { content: String(value) } }] } };
    if (name === "Notes" || name === "Tracking Numbers" || name === "Project ID by PO")
      return { [name]: { rich_text: [{ text: { content: String(value) } }] } };
    if (name === "Status")
      return { Status: { select: value ? { name: value } : null } };
    if (name === "Priority")
      return { Priority: { select: value ? { name: value } : null } };
    if (name === "Quantity")
      return { Quantity: { number: value === "" || value === null ? null : Number(value) } };
    // Date fields
    if (["Design Timeline","Production Timeline","Shipping Timeline","Target In-Hands Date","Actual In-Hands Date"].includes(name)) {
      const v = typeof value === "object" ? value : { start: value, end: "" };
      return { [name]: { date: v.start ? { start: v.start, end: v.end || null } : null } };
    }
    return null;
  };

  // ── Line Items helpers ───────────────────────────────────────────────────
  const fetchLineItems = uc(async () => {
    setLiLoading(true); setLiError(null);
    try {
      const rows = await queryAll(DB.lineItems, {
        property: "Project",
        relation: { contains: project.pageId },
      });
      setLineItems(rows.map(r => {
        const p = r.properties;
        const txt = (f) => (f?.rich_text || f?.title || []).map(t => t.plain_text).join("");
        return {
          id: r.id,
          name:        txt(p["Line Item"]),
          skuIds:      (p["SKU"]?.relation || []).map(x => x.id),
          productCode: txt(p["Product Code"]),
          fileTag:     txt(p["File Tag"]),
          quantity:    p["Quantity"]?.number ?? "",
          unitCost:    p["Unit Cost"]?.number ?? "",
          destination: p["Destination"]?.select?.name || "",
          status:      p["Status"]?.select?.name || "Pending",
          notes:       txt(p["Notes"]),
        };
      }));
    } catch(e) { setLiError(e.message); }
    setLiLoading(false);
  }, [project.pageId]);

  // Load line items when tab becomes active
  ue(() => {
    if (tab === "line-items" && lineItems === null) fetchLineItems();
  }, [tab]);

  const openLiNew = () => {
    setLiForm({ name:"", productCode:"", fileTag:"", quantity:"", unitCost:"", destination:"", status:"Pending", notes:"" });
    setSkuSearch(""); setSkuResults([]); setSkuPicked(null);
    setLiEdit("new"); setLiSaveErr(null);
  };

  const openLiEdit = (row) => {
    setLiForm({ ...row, quantity: row.quantity === "" ? "" : String(row.quantity), unitCost: row.unitCost === "" ? "" : String(row.unitCost) });
    setSkuSearch(row.productCode || ""); setSkuResults([]); setSkuPicked(null);
    setLiEdit(row); setLiSaveErr(null);
  };

  const searchSkus = uc(async (q) => {
    if (!q.trim()) { setSkuResults([]); return; }
    setSkuSearching(true);
    try {
      const rows = await queryAll(DB.skus, {
        or: [
          { property: "Product Code", rich_text: { contains: q } },
          { property: "File Tag",     rich_text: { contains: q } },
          { property: "SKU Name",     title:     { contains: q } },
        ]
      });
      setSkuResults(rows.slice(0,8).map(r => {
        const p = r.properties;
        const txt = (f) => (f?.rich_text || f?.title || []).map(t => t.plain_text).join("");
        return {
          id:          r.id,
          name:        txt(p["SKU Name"] || p[Object.keys(p).find(k => p[k].type === "title")]),
          productCode: txt(p["Product Code"]),
          fileTag:     txt(p["File Tag"]),
        };
      }));
    } catch { setSkuResults([]); }
    setSkuSearching(false);
  }, []);

  // Debounce SKU search
  const skuSearchTimer = React.useRef(null);
  const handleSkuInput = (val) => {
    setSkuSearch(val);
    setSkuPicked(null);
    clearTimeout(skuSearchTimer.current);
    skuSearchTimer.current = setTimeout(() => searchSkus(val), 300);
  };

  const pickSku = (sku) => {
    setSkuPicked(sku);
    setSkuSearch(sku.productCode + (sku.fileTag ? " / " + sku.fileTag : ""));
    setSkuResults([]);
    setLiForm(f => ({ ...f, productCode: sku.productCode, fileTag: sku.fileTag,
      name: f.name || (sku.productCode + (sku.fileTag ? " — " + sku.fileTag : "")) }));
  };

  const saveLiRow = uc(async () => {
    if (!skuPicked && liEdit === "new") { setLiSaveErr("Select a SKU first"); return; }
    setLiSaving(true); setLiSaveErr(null);
    const qty  = liForm.quantity  !== "" ? parseFloat(liForm.quantity)  : null;
    const cost = liForm.unitCost  !== "" ? parseFloat(liForm.unitCost)  : null;
    const props = {
      "Line Item":    { title:      [{ text: { content: liForm.name || liForm.productCode || "Line Item" } }] },
      "Project":      { relation:   [{ id: project.pageId }] },
      "Product Code": { rich_text:  [{ text: { content: liForm.productCode || "" } }] },
      "File Tag":     { rich_text:  [{ text: { content: liForm.fileTag     || "" } }] },
      "Quantity":     { number:     isNaN(qty)  ? null : qty  },
      "Unit Cost":    { number:     isNaN(cost) ? null : cost },
      "Destination":  { select:     liForm.destination ? { name: liForm.destination } : null },
      "Status":       { select:     { name: liForm.status || "Pending" } },
      "Notes":        { rich_text:  [{ text: { content: liForm.notes || "" } }] },
    };
    if (skuPicked || (liEdit !== "new" && liEdit.skuIds?.length > 0)) {
      const skuId = skuPicked?.id || liEdit.skuIds[0];
      props["SKU"] = { relation: [{ id: skuId }] };
    }
    try {
      if (liEdit === "new") {
        const res = await fetch(`${WORKER_URL}/page`, {
          method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ parent: { database_id: DB.lineItems }, properties: props }),
        });
        const data = await res.json();
        if (data.error) throw new Error(JSON.stringify(data.error));
      } else {
        const res = await fetch(`${WORKER_URL}/page/${liEdit.id}`, {
          method: "PATCH", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ properties: props }),
        });
        const data = await res.json();
        if (data.error) throw new Error(JSON.stringify(data.error));
      }
      setLiEdit(null);
      await fetchLineItems();
    } catch(e) { setLiSaveErr(e.message); }
    setLiSaving(false);
  }, [project.pageId, liEdit, liForm, skuPicked]);

    // ── Modal PO upload helpers ───────────────────────────────────────────────
  const uploadModalPoFile = uc(async (index) => {
    setModalPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "uploading" } : f));
    try {
      const file = modalPoFiles[index] || (() => { throw new Error("file gone"); })();
      const res = await fetch(`${WORKER_URL}/upload-po`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ filename: file.name, mimeType: file.mimeType, base64: file.base64 }),
      });
      const data = await res.json();
      if (!res.ok || data.error) throw new Error(JSON.stringify(data.error));
      // Patch the page's POs property immediately with the new file
      const currentFiles = (pageData?.properties?.["POs"]?.files || []).map(f => ({
        type: f.type === "file_upload" ? "file_upload" : "external",
        ...(f.type === "file_upload" ? { file_upload: { id: f.file_upload?.id } } : { external: { url: f.external?.url }, name: f.name }),
      }));
      currentFiles.push({ type: "file_upload", file_upload: { id: data.id } });
      await fetch(`${WORKER_URL}/page/${project.pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: { POs: { files: currentFiles } } }),
      });
      // Refresh pageData so the files list updates
      const fresh = await fetch(`${WORKER_URL}/page/${project.pageId}`).then(r => r.json());
      setPageData(fresh);
      setModalPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "uploaded", id: data.id } : f));
    } catch (e) {
      setModalPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "error", error: e.message } : f));
    }
  }, [project.pageId, pageData, modalPoFiles]);

  const handleModalPoFilePick = async (e) => {
    const files = Array.from(e.target.files || []);
    e.target.value = "";
    const newEntries = [];
    for (const file of files) {
      const base64 = await new Promise((res, rej) => {
        const reader = new FileReader();
        reader.onload = () => res(reader.result.split(",")[1]);
        reader.onerror = rej;
        reader.readAsDataURL(file);
      });
      newEntries.push({ name: file.name, mimeType: file.type || "application/pdf", base64, status: "pending", id: null });
    }
    setModalPoFiles(fs => {
      const startIdx = fs.length;
      const updated = [...fs, ...newEntries];
      newEntries.forEach((_, i) => setTimeout(() => uploadModalPoFile(startIdx + i), 0));
      return updated;
    });
  };

  // ── Save a single field ────────────────────────────────────────────────────
  const saveField = uc(async (name, value) => {
    const patch = buildPatch(name, value);
    if (!patch) return;
    setSaving(s => ({ ...s, [name]: "saving" }));
    try {
      const res = await fetch(`${WORKER_URL}/page/${project.pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: patch }),
      });
      if (!res.ok) throw new Error();
      setSaving(s => ({ ...s, [name]: "saved" }));
      setTimeout(() => setSaving(s => { const n = { ...s }; delete n[name]; return n; }), 1800);
    } catch {
      setSaving(s => ({ ...s, [name]: "error" }));
      setTimeout(() => setSaving(s => { const n = { ...s }; delete n[name]; return n; }), 3000);
    }
  }, [project.pageId]);

  // ── Field change helpers ───────────────────────────────────────────────────
  const setField = (name, value) => setFields(f => ({ ...f, [name]: value }));
  const handleBlur = (name) => saveField(name, fields[name]);
  const handleSelectChange = (name, value) => {
    setField(name, value);
    saveField(name, value);
  };
  const handleDateChange = (name, edge, value) => {
    const next = typeof fields[name] === "object"
      ? { ...fields[name], [edge]: value }
      : { start: "", end: "", [edge]: value };
    setField(name, next);
    saveField(name, next);
  };

  // ── Comment post ──────────────────────────────────────────────────────────
  const handlePost = async () => {
    const text = commentText.trim();
    if (!text || posting) return;
    setPosting(true);
    setCommentErr(null);
    try {
      await postComment(project.pageId, text);
      setCommentText("");
      const fresh = await fetchPageComments(project.pageId);
      setComments(fresh);
      if (onCommentPosted) onCommentPosted(project.pageId, fresh);
    } catch { setCommentErr("Failed to post. Try again."); }
    finally   { setPosting(false); }
  };

  // ── Helpers ────────────────────────────────────────────────────────────────
  const saveIndicator = (name) => {
    const s = saving[name];
    if (!s) return null;
    return (
      <span style={{ fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase",
        color: s === "saved" ? C.green : s === "error" ? "#A0303A" : C.muted,
        marginLeft: 6, transition: "opacity 0.3s" }}>
        {s === "saving" ? "Saving…" : s === "saved" ? "✓ Saved" : "✗ Error"}
      </span>
    );
  };

  const labelStyle = {
    fontSize: 10, letterSpacing: "0.18em", textTransform: "uppercase",
    color: C.muted, marginBottom: 4, display: "flex", alignItems: "center",
  };
  const inputStyle = {
    width: "100%", boxSizing: "border-box", padding: "7px 10px",
    border: `1px solid ${C.border}`, background: C.bg, color: C.text,
    fontFamily: FONT, fontSize: 11,
    outline: "none", transition: "border-color 0.15s", borderRadius: 6,
  };
  const selectStyle = { ...inputStyle, cursor: "pointer" };
  const fieldWrap = { marginBottom: 14 };

  const formatCmtDate = (iso) => {
    const d = new Date(iso);
    return d.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric", hour: "2-digit", minute: "2-digit" });
  };

  // ── Render ─────────────────────────────────────────────────────────────────
  return (
    <div onClick={onClose} style={{
      position: "fixed", inset: 0, zIndex: 1000,
      background: "rgba(28,25,22,0.6)",
      display: "flex", alignItems: "center", justifyContent: "center",
      padding: 24,
    }}>
      <div onClick={e => e.stopPropagation()} style={{
        background: C.white, width: "100%", maxWidth: 680,
        border: `1px solid ${C.border}`,
        borderRadius: 14,
        boxShadow: "0 12px 48px rgba(0,0,0,0.22)",
        display: "flex", flexDirection: "column", maxHeight: "88vh",
        overflow: "hidden",
        fontFamily: FONT,
      }}>

        {/* ── Modal header ── */}
        <div style={{
          padding: "16px 22px 0", borderBottom: `1px solid ${C.border}`,
          background: C.surface, flexShrink: 0,
        }}>
          <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", marginBottom: 12 }}>
            <div>
              {project.baseField && <div style={{ fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase", color: C.muted, marginBottom: 3 }}>
                {project.baseField} · {(project.label || "").endsWith("(End)") ? "End Date" : (project.label || "").endsWith("(Start)") ? "Start Date" : "Date"} · {project.dateStr}
              </div>}
              <div style={{ fontSize: 15, fontWeight: 600, color: C.text, letterSpacing: "0.01em" }}>
                {fields["Project Name"] || project.projectName || project.name}
              </div>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              {fields["Status"] && (
                <span style={{
                  fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase",
                  color: STATUS_COLORS[fields["Status"]] || C.muted,
                  border: `1px solid ${STATUS_COLORS[fields["Status"]] || C.border}`,
                  padding: "2px 8px",
                }}>{fields["Status"]}</span>
              )}
              <button onClick={onClose} style={{
                background: "none", border: "none", cursor: "pointer",
                color: C.muted, fontSize: 20, lineHeight: 1, padding: "0 2px",
              }}>×</button>
            </div>
          </div>
          {/* Tabs */}
          <div style={{ display: "flex", gap: 0 }}>
            {["details","line-items","comments"].map(t => (
              <button key={t} onClick={() => { setTab(t); if (t === "comments" && commentRef.current) setTimeout(() => commentRef.current?.focus(), 50); }}
                style={{
                  padding: "8px 18px", border: "none", background: "none",
                  borderBottom: tab === t ? `2px solid ${C.accent}` : "2px solid transparent",
                  fontFamily: FONT,
                  fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase",
                  color: tab === t ? C.accent : C.muted, cursor: "pointer",
                  marginBottom: -1,
                }}>
                {t === "comments" ? `Comments${comments.length > 0 ? ` (${comments.length})` : ""}` : t === "line-items" ? `Line Items${lineItems ? ` (${lineItems.length})` : ""}` : "Details"}
              </button>
            ))}
          </div>
        </div>

        {/* ── Details tab ── */}
        {tab === "details" && (
          <div style={{ flex: 1, overflowY: "auto", padding: "20px 22px" }}>
            {loading ? (
              <div style={{ textAlign: "center", padding: "40px 0", fontSize: 11, letterSpacing: "0.16em",
                textTransform: "uppercase", color: C.muted }}>
                <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block", marginRight: 8 }}>◆</span>
                Loading…
              </div>
            ) : (<>

              {/* ── Row: Name + Status ── */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
                <div>
                  <div style={labelStyle}>Project Name {saveIndicator("Project Name")}</div>
                  <input style={inputStyle} value={fields["Project Name"] || ""}
                    onChange={e => setField("Project Name", e.target.value)}
                    onBlur={() => handleBlur("Project Name")}
                    onFocus={e => e.target.style.borderColor = C.accent}
                    onBlurCapture={e => e.target.style.borderColor = C.border}
                  />
                </div>
                <div>
                  <div style={labelStyle}>Status {saveIndicator("Status")}</div>
                  <select style={selectStyle} value={fields["Status"] || ""}
                    onChange={e => handleSelectChange("Status", e.target.value)}>
                    <option value="">— None —</option>
                    {STATUS_OPTS.map(o => <option key={o} value={o}>{o}</option>)}
                  </select>
                </div>
              </div>

              {/* ── Row: Priority + Quantity ── */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 14 }}>
                <div>
                  <div style={labelStyle}>Priority {saveIndicator("Priority")}</div>
                  <select style={selectStyle} value={fields["Priority"] || ""}
                    onChange={e => handleSelectChange("Priority", e.target.value)}>
                    <option value="">— None —</option>
                    {PRIORITY_OPTS.map(o => <option key={o} value={o}>{o}</option>)}
                  </select>
                </div>
                <div>
                  <div style={labelStyle}>Quantity {saveIndicator("Quantity")}</div>
                  <input type="number" style={inputStyle} value={fields["Quantity"] ?? ""}
                    onChange={e => setField("Quantity", e.target.value)}
                    onBlur={() => handleBlur("Quantity")}
                    onFocus={e => e.target.style.borderColor = C.accent}
                    onBlurCapture={e => e.target.style.borderColor = C.border}
                  />
                </div>
              </div>

              {/* ── Section: Timelines ── */}
              <div style={{ fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                color: C.accent, borderBottom: `1px solid ${C.border}`, paddingBottom: 5,
                marginBottom: 14, marginTop: 6 }}>Timelines</div>

              {["Design Timeline","Production Timeline","Shipping Timeline"].map(name => {
                const val = fields[name] || { start: "", end: "" };
                return (
                  <div key={name} style={{ marginBottom: 14 }}>
                    <div style={labelStyle}>{name} {saveIndicator(name)}</div>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                      <div>
                        <div style={{ fontSize: 10, color: C.muted, marginBottom: 3, letterSpacing: "0.1em" }}>Start</div>
                        <input type="date" style={inputStyle} value={val.start || ""}
                          onChange={e => handleDateChange(name, "start", e.target.value)} />
                      </div>
                      <div>
                        <div style={{ fontSize: 10, color: C.muted, marginBottom: 3, letterSpacing: "0.1em" }}>End</div>
                        <input type="date" style={inputStyle} value={val.end || ""}
                          onChange={e => handleDateChange(name, "end", e.target.value)} />
                      </div>
                    </div>
                  </div>
                );
              })}

              {/* ── Single dates ── */}
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginBottom: 8 }}>
                {["Target In-Hands Date","Actual In-Hands Date"].map(name => {
                  const val = fields[name] || { start: "", end: "" };
                  return (
                    <div key={name}>
                      <div style={labelStyle}>{name} {saveIndicator(name)}</div>
                      <input type="date" style={inputStyle} value={val.start || ""}
                        onChange={e => handleDateChange(name, "start", e.target.value)} />
                    </div>
                  );
                })}
              </div>

              {/* ── Delta badge ── */}
              {(() => {
                const target = (fields["Target In-Hands Date"]?.start || "");
                const actual = (fields["Actual In-Hands Date"]?.start || "");
                if (!target || !actual) return null;
                const t = new Date(target + "T00:00:00"), a = new Date(actual + "T00:00:00");
                const diff = Math.round((a - t) / 86400000);
                const late  = diff > 0;
                const early = diff < 0;
                const col  = late ? "#E05252" : early ? C.accent : "#9CA3AF";
                const label = diff === 0 ? "On time" : late ? `${diff} day${Math.abs(diff)!==1?"s":""} late` : `${Math.abs(diff)} day${Math.abs(diff)!==1?"s":""} early`;
                const icon  = late ? "▲" : early ? "▼" : "●";
                return (
                  <div style={{ display:"flex", alignItems:"center", gap:8, marginBottom:14, padding:"8px 12px",
                    background: col+"12", border:`1px solid ${col}30`, borderRadius:8 }}>
                    <span style={{ color:col, fontSize:13 }}>{icon}</span>
                    <span style={{ fontFamily:FONT, fontSize:12, fontWeight:600, color:col }}>{label}</span>
                    <span style={{ fontFamily:FONT, fontSize:11, color:C.muted, marginLeft:"auto" }}>
                      {new Date(target+"T00:00:00").toLocaleDateString("en-US",{month:"short",day:"numeric"})}
                      {" → "}
                      {new Date(actual+"T00:00:00").toLocaleDateString("en-US",{month:"short",day:"numeric"})}
                    </span>
                  </div>
                );
              })()}

              {/* ── Section: Details ── */}
              <div style={{ fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                color: C.accent, borderBottom: `1px solid ${C.border}`, paddingBottom: 5,
                marginBottom: 14, marginTop: 6 }}>Project Details</div>

              <div style={fieldWrap}>
                <div style={labelStyle}>Project ID by PO {saveIndicator("Project ID by PO")}</div>
                <input style={inputStyle} value={fields["Project ID by PO"] || ""}
                  onChange={e => setField("Project ID by PO", e.target.value)}
                  onBlur={() => handleBlur("Project ID by PO")}
                  onFocus={e => e.target.style.borderColor = C.accent}
                  onBlurCapture={e => e.target.style.borderColor = C.border}
                />
              </div>

              <div style={fieldWrap}>
                <div style={labelStyle}>Tracking Numbers {saveIndicator("Tracking Numbers")}</div>
                <input style={inputStyle} value={fields["Tracking Numbers"] || ""}
                  onChange={e => setField("Tracking Numbers", e.target.value)}
                  onBlur={() => handleBlur("Tracking Numbers")}
                  onFocus={e => e.target.style.borderColor = C.accent}
                  onBlurCapture={e => e.target.style.borderColor = C.border}
                />
              </div>

              <div style={fieldWrap}>
                <div style={labelStyle}>Notes {saveIndicator("Notes")}</div>
                <textarea rows={4} style={{ ...inputStyle, resize: "vertical", lineHeight: 1.6 }}
                  value={fields["Notes"] || ""}
                  onChange={e => setField("Notes", e.target.value)}
                  onBlur={() => handleBlur("Notes")}
                  onFocus={e => e.target.style.borderColor = C.accent}
                  onBlurCapture={e => e.target.style.borderColor = C.border}
                />
              </div>

              {/* ── Relations ── */}
              {pageData && (() => {
                const p = pageData.properties || {};
                const relItems = Object.entries(p).filter(([, v]) => v.type === "relation" && v.relation?.length > 0);
                if (!relItems.length) return null;
                return (<>
                  <div style={{ fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                    color: C.accent, borderBottom: `1px solid ${C.border}`, paddingBottom: 5,
                    marginBottom: 14, marginTop: 6 }}>Linked Records</div>
                  {relItems.map(([k, v]) => {
                    const resolved = relationNames[k];
                    return (
                      <div key={k} style={{ marginBottom: 12 }}>
                        <div style={labelStyle}>{k}</div>
                        {resolved ? (
                          <div style={{ display: "flex", flexDirection: "column", gap: 3 }}>
                            {resolved.map(({ id, name }) => (
                              <div key={id} style={{
                                fontSize: 10, color: C.text, letterSpacing: "0.04em",
                                padding: "4px 8px", background: C.surface,
                                border: `1px solid ${C.border}`, display: "inline-flex",
                                alignItems: "center", gap: 6, alignSelf: "flex-start",
                              }}>
                                <span style={{ color: C.accent, fontSize: 10 }}>◆</span>
                                {name}
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div style={{ fontSize: 10, color: C.muted, letterSpacing: "0.08em" }}>
                            <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block", marginRight: 6, fontSize: 10 }}>◆</span>
                            Resolving {v.relation.length} record{v.relation.length > 1 ? "s" : ""}…
                          </div>
                        )}
                      </div>
                    );
                  })}
                </>);
              })()}

              {/* ── POs / Files (with upload) ── */}
              {pageData && (() => {
                const p = pageData.properties || {};
                // Collect all file-type fields
                const fileFields = Object.entries(p).filter(([, v]) => v.type === "files");
                const poField    = fileFields.find(([k]) => k === "POs" || k === "PO");
                const otherFiles = fileFields.filter(([k]) => k !== "POs" && k !== "PO");
                const hasAny     = fileFields.some(([, v]) => v.files?.length > 0) || modalPoFiles.length > 0 || true;
                return (<>
                  <div style={{ fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                    color: C.accent, borderBottom: `1px solid ${C.border}`, paddingBottom: 5,
                    marginBottom: 14, marginTop: 6 }}>Purchase Orders & Files</div>

                  {/* Existing PO files */}
                  {poField && poField[1].files?.length > 0 && (
                    <div style={{ marginBottom: 10 }}>
                      <div style={labelStyle}>{poField[0]}</div>
                      {poField[1].files.map((f, fi) => (
                        <a key={fi} href={f.file?.url || f.external?.url || "#"} target="_blank" rel="noreferrer"
                          style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 10, color: C.accent,
                            letterSpacing: "0.04em", textDecoration: "none", marginBottom: 4,
                            padding: "5px 8px", background: C.surface, border: `1px solid ${C.border}` }}>
                          <span>📄</span>
                          <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                            {f.name}
                          </span>
                          <span style={{ marginLeft: "auto", fontSize: 10, flexShrink: 0 }}>↗</span>
                        </a>
                      ))}
                    </div>
                  )}

                  {/* Other file fields */}
                  {otherFiles.filter(([, v]) => v.files?.length > 0).map(([k, v]) => (
                    <div key={k} style={{ marginBottom: 10 }}>
                      <div style={labelStyle}>{k}</div>
                      {v.files.map((f, fi) => (
                        <a key={fi} href={f.file?.url || f.external?.url || "#"} target="_blank" rel="noreferrer"
                          style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 10, color: C.accent,
                            letterSpacing: "0.04em", textDecoration: "none", marginBottom: 4 }}>
                          <span>📄</span> {f.name} <span style={{ marginLeft: "auto", fontSize: 8 }}>↗</span>
                        </a>
                      ))}
                    </div>
                  ))}

                  {/* Upload new PO */}
                  <div style={{ marginBottom: 6 }}>
                    <div style={labelStyle}>Upload PO</div>
                    <div style={{
                      border: `1.5px dashed ${modalPoFiles.length > 0 ? C.accent : C.border}`,
                      padding: "10px 14px", cursor: "pointer", display: "flex", alignItems: "center", gap: 10,
                      background: modalPoFiles.length > 0 ? C.accentPale : "transparent",
                      transition: "border-color 0.15s",
                    }}
                      onClick={() => document.getElementById("modal-po-input").click()}
                      onDragOver={e => { e.preventDefault(); e.currentTarget.style.borderColor = C.accent; }}
                      onDragLeave={e => { e.currentTarget.style.borderColor = modalPoFiles.length > 0 ? C.accent : C.border; }}
                      onDrop={e => {
                        e.preventDefault();
                        e.currentTarget.style.borderColor = C.border;
                        handleModalPoFilePick({ target: { files: e.dataTransfer.files, value: "" } });
                      }}
                    >
                      <svg width="15" height="15" viewBox="0 0 24 24" fill="none"
                        stroke={modalPoFiles.length > 0 ? C.accent : C.muted} strokeWidth="1.8">
                        <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/>
                        <polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
                      </svg>
                      <div>
                        <div style={{ fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase",
                          color: modalPoFiles.length > 0 ? C.accent : C.muted, marginBottom: 1 }}>
                          {modalPoFiles.length > 0 ? `${modalPoFiles.length} file${modalPoFiles.length > 1 ? "s" : ""} queued` : "Attach PDF or CSV"}
                        </div>
                        <div style={{ fontSize: 10, color: C.muted, letterSpacing: "0.06em" }}>
                          Click or drag & drop · uploads directly to this Notion page
                        </div>
                      </div>
                      <input id="modal-po-input" type="file" accept=".pdf,.csv"
                        multiple style={{ display: "none" }} onChange={handleModalPoFilePick} />
                    </div>
                    {/* Queued file list */}
                    {modalPoFiles.length > 0 && (
                      <div style={{ marginTop: 6, display: "flex", flexDirection: "column", gap: 3 }}>
                        {modalPoFiles.map((f, i) => (
                          <div key={i} style={{ display: "flex", alignItems: "center", justifyContent: "space-between",
                            padding: "5px 8px", background: C.surface, border: `1px solid ${C.border}` }}>
                            <div style={{ display: "flex", alignItems: "center", gap: 6, minWidth: 0 }}>
                              <span style={{ fontSize: 11 }}>{f.name.endsWith(".csv") ? "📊" : "📄"}</span>
                              <span style={{ fontSize: 10, color: C.text, overflow: "hidden",
                                textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{f.name}</span>
                            </div>
                            <div style={{ display: "flex", alignItems: "center", gap: 6, flexShrink: 0 }}>
                              <span style={{ fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", fontWeight: 600,
                                color: f.status === "uploaded" ? C.green : f.status === "error" ? C.orangeDim
                                     : f.status === "uploading" ? C.accent : C.muted }}>
                                {f.status === "uploaded" ? "✓ Saved" : f.status === "error" ? "✗ Failed"
                                : f.status === "uploading" ? "↑ Uploading…" : "Pending"}
                              </span>
                              {f.status === "error" && (
                                <button onClick={() => uploadModalPoFile(i)} style={{
                                  fontSize: 10, background: "none", border: `1px solid ${C.border}`,
                                  color: C.muted, cursor: "pointer", padding: "3px 7px",
                                  fontFamily: FONT,
                                  letterSpacing: "0.1em", textTransform: "uppercase",
                                }}>Retry</button>
                              )}
                              {f.status !== "uploading" && (
                                <button onClick={() => setModalPoFiles(fs => fs.filter((_, j) => j !== i))}
                                  style={{ background: "none", border: "none", cursor: "pointer",
                                    color: C.muted, fontSize: 14, lineHeight: 1, padding: "0 2px" }}>×</button>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </>);
              })()}

            </>)}
          </div>
        )}

        {/* ── Line Items tab ── */}
        {tab === "line-items" && (() => {
          const sans = "'Outfit','DM Sans',sans-serif";
          const mono = FONT;
          const DEST_OPTS = ["CA Site","OR Site","HEMP Site","EXT. WAREHOUSE"];
          const STATUS_OPTS_LI = ["Pending","Confirmed","In Production","Received","Cancelled"];
          const DEST_COLOR = { "CA Site":"#5B9CF6","OR Site":C.accent,"HEMP Site":"#F5A623","EXT. WAREHOUSE":"#FF8C42" };
          const LI_STATUS_COLOR = { "Pending":"#9CA3AF","Confirmed":"#5B9CF6","In Production":"#F5A623","Received":C.accent,"Cancelled":"#E05252" };
          const fmt$ = (n) => n != null && !isNaN(n) ? `$${Number(n).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2})}` : "—";
          const fmtQ = (n) => n != null && n !== "" ? Number(n).toLocaleString() : "—";
          const totalQty  = (lineItems||[]).reduce((s,r) => s + (Number(r.quantity)||0), 0);
          const totalCost = (lineItems||[]).reduce((s,r) => s + ((Number(r.quantity)||0)*(Number(r.unitCost)||0)), 0);
          const inputSt = {
            width:"100%", boxSizing:"border-box", background: C.bg,
            border:`1px solid ${C.border}`, borderRadius:6, padding:"8px 10px",
            fontFamily:mono, fontSize:12, color:C.text, outline:"none",
          };
          return (
            <div style={{ flex:1, display:"flex", flexDirection:"column", minHeight:0 }}>

              {/* Toolbar */}
              <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", padding:"10px 20px", borderBottom:`1px solid ${C.border}`, flexShrink:0 }}>
                <span style={{ fontFamily:sans, fontSize:11, color:C.muted, letterSpacing:"0.08em", textTransform:"uppercase" }}>
                  {liLoading ? "Loading…" : liError ? `Error: ${liError}` : `${(lineItems||[]).length} line item${(lineItems||[]).length!==1?"s":""}`}
                </span>
                <div style={{ display:"flex", gap:8 }}>
                  <button onClick={fetchLineItems} style={{ background:"none", border:`1px solid ${C.border}`, borderRadius:999, padding:"5px 10px", fontFamily:mono, fontSize:11, color:C.muted, cursor:"pointer", outline:"none" }}>↻</button>
                  <button onClick={openLiNew} style={{ background:C.accent, border:"none", borderRadius:999, padding:"6px 16px", fontFamily:sans, fontSize:12, fontWeight:600, color:"#fff", cursor:"pointer", outline:"none", display:"flex", alignItems:"center", gap:6 }}>
                    <svg width="10" height="10" viewBox="0 0 10 10"><line x1="5" y1="1" x2="5" y2="9" stroke="white" strokeWidth="2" strokeLinecap="round"/><line x1="1" y1="5" x2="9" y2="5" stroke="white" strokeWidth="2" strokeLinecap="round"/></svg>
                    Add SKU
                  </button>
                </div>
              </div>

              {/* Row list */}
              <div style={{ flex:1, overflowY:"auto" }}>
                {liLoading && (
                  <div style={{ padding:"40px 0", textAlign:"center", fontFamily:sans, fontSize:11, color:C.muted, letterSpacing:"0.12em", textTransform:"uppercase" }}>
                    <span style={{ animation:"spin 1.2s linear infinite", display:"inline-block", marginRight:8 }}>◆</span>Loading…
                  </div>
                )}
                {!liLoading && (lineItems||[]).length === 0 && (
                  <div style={{ padding:"40px 0", textAlign:"center", fontFamily:sans, fontSize:12, color:C.muted }}>
                    No line items yet — add SKUs to track quantities and costs
                  </div>
                )}
                {!liLoading && (lineItems||[]).length > 0 && (
                  <table style={{ width:"100%", borderCollapse:"collapse", fontFamily:mono, fontSize:12 }}>
                    <thead>
                      <tr style={{ borderBottom:`1px solid ${C.border}` }}>
                        {["Product Code","File Tag","Qty","Unit Cost","Total","Destination","Status",""].map(h => (
                          <th key={h} style={{ padding:"8px 12px", textAlign:"left", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", whiteSpace:"nowrap" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {(lineItems||[]).map(row => (
                        <tr key={row.id} style={{ borderBottom:`1px solid ${C.border}` }}
                          onMouseEnter={e=>e.currentTarget.style.background=C.bg}
                          onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                          <td style={{ padding:"10px 12px", color:C.text, fontWeight:500 }}>{row.productCode||"—"}</td>
                          <td style={{ padding:"10px 12px", color:C.muted }}>{row.fileTag||"—"}</td>
                          <td style={{ padding:"10px 12px", color:C.text }}>{fmtQ(row.quantity)}</td>
                          <td style={{ padding:"10px 12px", color:C.text }}>{fmt$(row.unitCost)}</td>
                          <td style={{ padding:"10px 12px", color:C.accent, fontWeight:500 }}>{fmt$((Number(row.quantity)||0)*(Number(row.unitCost)||0))}</td>
                          <td style={{ padding:"10px 12px" }}>
                            {row.destination ? (
                              <span style={{ fontFamily:sans, fontSize:10, fontWeight:600, color:DEST_COLOR[row.destination]||C.muted, background:`${DEST_COLOR[row.destination]||C.muted}18`, borderRadius:4, padding:"2px 7px" }}>{row.destination}</span>
                            ) : <span style={{ color:C.muted }}>—</span>}
                          </td>
                          <td style={{ padding:"10px 12px" }}>
                            <span style={{ fontFamily:sans, fontSize:10, fontWeight:600, color:LI_STATUS_COLOR[row.status]||C.muted, background:`${LI_STATUS_COLOR[row.status]||C.muted}18`, borderRadius:4, padding:"2px 7px" }}>{row.status}</span>
                          </td>
                          <td style={{ padding:"10px 12px" }}>
                            <button onClick={()=>openLiEdit(row)} style={{ background:"none", border:`1px solid ${C.border}`, borderRadius:6, padding:"3px 10px", fontFamily:sans, fontSize:11, color:C.muted, cursor:"pointer", outline:"none" }}
                              onMouseEnter={e=>{e.currentTarget.style.borderColor=C.accent;e.currentTarget.style.color=C.accent;}}
                              onMouseLeave={e=>{e.currentTarget.style.borderColor=C.border;e.currentTarget.style.color=C.muted;}}>
                              Edit
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>

              {/* Totals footer */}
              {(lineItems||[]).length > 0 && (
                <div style={{ borderTop:`1px solid ${C.border}`, padding:"10px 20px", display:"flex", gap:24, flexShrink:0, background:C.white }}>
                  <span style={{ fontFamily:sans, fontSize:11, color:C.muted }}>
                    Total Units: <strong style={{ color:C.text }}>{totalQty.toLocaleString()}</strong>
                  </span>
                  <span style={{ fontFamily:sans, fontSize:11, color:C.muted }}>
                    Total Cost: <strong style={{ color:C.accent }}>{fmt$(totalCost)}</strong>
                  </span>
                </div>
              )}

              {/* ── Edit / Add drawer ── */}
              {liEdit !== null && (
                <div style={{ position:"absolute", inset:0, zIndex:10, display:"flex" }} onClick={e=>{if(e.target===e.currentTarget)setLiEdit(null);}}>
                  <div style={{ position:"absolute", inset:0, background:"rgba(0,0,0,0.35)" }}/>
                  <div style={{ position:"absolute", right:0, top:0, bottom:0, width:380, background:C.white, borderLeft:`1px solid ${C.border}`, display:"flex", flexDirection:"column", zIndex:1 }}>
                    {/* Drawer header */}
                    <div style={{ display:"flex", alignItems:"center", justifyContent:"space-between", padding:"16px 18px", borderBottom:`1px solid ${C.border}`, flexShrink:0 }}>
                      <span style={{ fontFamily:sans, fontSize:13, fontWeight:600, color:C.text }}>{liEdit==="new" ? "Add Line Item" : "Edit Line Item"}</span>
                      <button onClick={()=>setLiEdit(null)} style={{ background:"none", border:"none", cursor:"pointer", color:C.muted, fontSize:18 }}>×</button>
                    </div>
                    {/* Drawer form */}
                    <div style={{ flex:1, overflowY:"auto", padding:18 }}>
                      <div style={{ display:"flex", flexDirection:"column", gap:14 }}>

                        {/* SKU search (new only) */}
                        {liEdit === "new" && (
                          <div>
                            <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Search SKU *</label>
                            <div style={{ position:"relative" }}>
                              <input value={skuSearch} onChange={e=>handleSkuInput(e.target.value)}
                                placeholder="Product code or file tag…" style={{ ...inputSt, borderColor: skuPicked ? C.accent : C.border }}/>
                              {skuSearching && <span style={{ position:"absolute", right:10, top:"50%", transform:"translateY(-50%)", fontFamily:mono, fontSize:10, color:C.muted }}>…</span>}
                            </div>
                            {skuPicked && (
                              <div style={{ marginTop:5, padding:"6px 10px", background:C.accentPale, border:`1px solid ${C.accent}`, borderRadius:6, fontFamily:mono, fontSize:11, color:C.accent }}>
                                ✓ {skuPicked.productCode}{skuPicked.fileTag ? " / "+skuPicked.fileTag : ""} — {skuPicked.name}
                              </div>
                            )}
                            {skuResults.length > 0 && !skuPicked && (
                              <div style={{ border:`1px solid ${C.border}`, borderRadius:6, marginTop:4, overflow:"hidden" }}>
                                {skuResults.map(s => (
                                  <div key={s.id} onClick={()=>pickSku(s)} style={{ padding:"8px 12px", cursor:"pointer", fontFamily:mono, fontSize:12, borderBottom:`1px solid ${C.border}` }}
                                    onMouseEnter={e=>e.currentTarget.style.background=C.bg}
                                    onMouseLeave={e=>e.currentTarget.style.background="white"}>
                                    <span style={{ color:C.text, fontWeight:500 }}>{s.productCode}</span>
                                    {s.fileTag && <span style={{ color:C.muted }}> / {s.fileTag}</span>}
                                    {s.name && <span style={{ color:C.muted, fontSize:11 }}> — {s.name}</span>}
                                  </div>
                                ))}
                              </div>
                            )}
                          </div>
                        )}

                        {/* Line item label */}
                        <div>
                          <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Label</label>
                          <input value={liForm.name||""} onChange={e=>setLiForm(f=>({...f,name:e.target.value}))} placeholder="Auto-filled from SKU" style={inputSt}/>
                        </div>

                        {/* Qty + Unit Cost */}
                        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
                          <div>
                            <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Quantity</label>
                            <input value={liForm.quantity||""} onChange={e=>setLiForm(f=>({...f,quantity:e.target.value}))} placeholder="5000" type="number" style={inputSt}/>
                          </div>
                          <div>
                            <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Unit Cost ($)</label>
                            <input value={liForm.unitCost||""} onChange={e=>setLiForm(f=>({...f,unitCost:e.target.value}))} placeholder="0.45" type="number" step="0.01" style={inputSt}/>
                          </div>
                        </div>

                        {/* Destination */}
                        <div>
                          <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Destination</label>
                          <div style={{ display:"flex", gap:6, flexWrap:"wrap" }}>
                            {DEST_OPTS.map(d => (
                              <button key={d} onClick={()=>setLiForm(f=>({...f,destination:d}))} style={{
                                background:liForm.destination===d?`${DEST_COLOR[d]}22`:"none",
                                border:`1px solid ${liForm.destination===d?DEST_COLOR[d]:C.border}`,
                                borderRadius:6, padding:"5px 11px", fontFamily:sans, fontSize:11,
                                fontWeight:liForm.destination===d?600:400,
                                color:liForm.destination===d?DEST_COLOR[d]:C.textMid, cursor:"pointer", outline:"none",
                              }}>{d}</button>
                            ))}
                          </div>
                        </div>

                        {/* Status */}
                        <div>
                          <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Status</label>
                          <div style={{ display:"flex", gap:6, flexWrap:"wrap" }}>
                            {STATUS_OPTS_LI.map(s => (
                              <button key={s} onClick={()=>setLiForm(f=>({...f,status:s}))} style={{
                                background:liForm.status===s?`${LI_STATUS_COLOR[s]}22`:"none",
                                border:`1px solid ${liForm.status===s?LI_STATUS_COLOR[s]:C.border}`,
                                borderRadius:6, padding:"5px 11px", fontFamily:sans, fontSize:11,
                                fontWeight:liForm.status===s?600:400,
                                color:liForm.status===s?LI_STATUS_COLOR[s]:C.textMid, cursor:"pointer", outline:"none",
                              }}>{s}</button>
                            ))}
                          </div>
                        </div>

                        {/* Notes */}
                        <div>
                          <label style={{ display:"block", fontFamily:sans, fontSize:10, fontWeight:600, color:C.muted, letterSpacing:"0.1em", textTransform:"uppercase", marginBottom:6 }}>Notes</label>
                          <textarea value={liForm.notes||""} onChange={e=>setLiForm(f=>({...f,notes:e.target.value}))} style={{ ...inputSt, minHeight:72, resize:"vertical" }} placeholder="PO ref, flags…"/>
                        </div>

                      </div>
                    </div>
                    {/* Drawer footer */}
                    <div style={{ padding:"12px 18px", borderTop:`1px solid ${C.border}`, flexShrink:0 }}>
                      {liSaveErr && <div style={{ fontFamily:sans, fontSize:12, color:"#E05252", marginBottom:8 }}>{liSaveErr}</div>}
                      <div style={{ display:"flex", gap:8 }}>
                        <button onClick={saveLiRow} disabled={liSaving} style={{ flex:1, background:C.accent, border:"none", borderRadius:999, padding:"9px 0", fontFamily:sans, fontSize:13, fontWeight:600, color:"#fff", cursor:liSaving?"default":"pointer", opacity:liSaving?0.7:1, outline:"none" }}>
                          {liSaving ? "Saving…" : liEdit==="new" ? "Add Line Item" : "Save Changes"}
                        </button>
                        <button onClick={()=>setLiEdit(null)} style={{ background:"none", border:`1px solid ${C.border}`, borderRadius:999, padding:"9px 18px", fontFamily:sans, fontSize:12, color:C.muted, cursor:"pointer", outline:"none" }}>Cancel</button>
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </div>
          );
        })()}

        {/* ── Comments tab ── */}
        {tab === "comments" && (
          <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
            {/* Comment list */}
            <div style={{ flex: 1, overflowY: "auto", padding: "16px 22px", display: "flex", flexDirection: "column", gap: 10 }}>
              {comments.length === 0 ? (
                <div style={{ textAlign: "center", padding: "32px 0", fontSize: 10,
                  letterSpacing: "0.12em", textTransform: "uppercase", color: C.muted }}>
                  No comments yet
                </div>
              ) : comments.map((c, i) => {
                const text = (c.rich_text || []).map(r => r.plain_text || r.text?.content || "").join("");
                const author = c.created_by?.name || "Unknown";
                const date = c.created_time ? formatCmtDate(c.created_time) : "";
                return (
                  <div key={i} style={{ padding: "10px 14px", background: C.surface, borderLeft: `3px solid ${C.border2}` }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 5 }}>
                      <span style={{ fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: C.accent, fontWeight: 600 }}>{author}</span>
                      <span style={{ fontSize: 11, color: C.muted, letterSpacing: "0.08em" }}>{date}</span>
                    </div>
                    <div style={{ fontSize: 12, color: C.text, lineHeight: 1.6 }}>{text}</div>
                  </div>
                );
              })}
            </div>
            {/* Comment input */}
            <div style={{ padding: "12px 22px 16px", borderTop: `1px solid ${C.border}`, flexShrink: 0, background: C.bg }}>
              {commentErr && <div style={{ fontSize: 11, color: "#A0303A", letterSpacing: "0.1em", marginBottom: 8 }}>{commentErr}</div>}
              <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
                <textarea ref={commentRef} value={commentText}
                  onChange={e => setCommentText(e.target.value)}
                  onKeyDown={e => { if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) handlePost(); }}
                  placeholder="Add a comment…" rows={2}
                  style={{ flex: 1, resize: "none", padding: "8px 12px",
                    border: `1px solid ${C.border}`, background: C.white, color: C.text,
                    fontFamily: FONT, fontSize: 12,
                    lineHeight: 1.5, outline: "none" }}
                />
                <button onClick={handlePost} disabled={!commentText.trim() || posting}
                  style={{
                    padding: "8px 16px", border: "none", height: 36, flexShrink: 0, alignSelf: "flex-end",
                    background: commentText.trim() && !posting ? C.accent : C.border,
                    color: "#fff", cursor: commentText.trim() && !posting ? "pointer" : "default",
                    fontFamily: FONT,
                    fontSize: 11, borderRadius: 6,
                    transition: "background 0.15s",
                  }}>{posting ? "…" : "Post"}</button>
              </div>
              <div style={{ fontSize: 10, color: C.muted, letterSpacing: "0.1em", marginTop: 5 }}>
                ⌘↵ to post · Posts as a Notion comment
              </div>
            </div>
          </div>
        )}

      </div>
    </div>
  );
}

// ─── COMPONENT ────────────────────────────────────────────────────────────────
// ─── COORDINATOR CHAT ─────────────────────────────────────────────────────────
function CoordinatorChat({ onNotify, agentConfig, coordTab, setCoordTab, compactMode = false }) {
  const mono = FONT;
  const { w: winW } = useWindowSize();

  const isMobile = winW < BP.mobile;
  const isTablet = winW < BP.tablet;

  // coordTab / setCoordTab received as props from App
  const [messages,   setMessages]   = React.useState([]);
  const [display,    setDisplay]    = React.useState([]);
  const [input,      setInput]      = React.useState("");
  const [loading,    setLoading]    = React.useState(false);
  // Notify InboxCharacter flame when coordinator is thinking
  React.useEffect(() => {
    if (loading) window.dispatchEvent(new CustomEvent("flame-surge", { detail: { hold: true } }));
  }, [loading]);
  const [activeTool, setActiveTool] = React.useState(null);
  const [menuOpen,     setMenuOpen]     = React.useState(false);
  const [hovered,      setHovered]      = React.useState(null);
  const [attachment,   setAttachment]   = React.useState(null);
  const [attachLoading,setAttachLoading]= React.useState(false);
  const [choiceSelections, setChoiceSelections] = React.useState({});
  const abortRef                        = React.useRef(false);
  const abortControllerRef              = React.useRef(null);
  const bottomRef                       = React.useRef(null);
  const textareaRef                     = React.useRef(null);
  const menuRef                         = React.useRef(null);
  const fileRef                         = React.useRef(null);

  React.useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [display, loading]);

  React.useEffect(() => {
    const el = textareaRef.current;
    if (!el) return;
    el.style.height = "auto";
    el.style.height = Math.min(el.scrollHeight, 160) + "px";
  }, [input]);

  // Close menu on outside click
  React.useEffect(() => {
    if (!menuOpen) return;
    const handler = (e) => { if (menuRef.current && !menuRef.current.contains(e.target)) setMenuOpen(false); };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [menuOpen]);

  // Coordinator action handlers
  const handleInput = (e) => {
    setInput(e.target.value);
    const ta = e.target;
    ta.style.height = "22px";
    ta.style.height = Math.min(ta.scrollHeight, 160) + "px";
  };

  const parseAssistantMessage = (text) => {
    const choicesMatch = text.match(/<choices>([\s\S]*?)<\/choices>/i);
    if (!choicesMatch) return [{ type: "assistant", text }];
    const before = text.slice(0, choicesMatch.index).trim();
    const after  = text.slice(choicesMatch.index + choicesMatch[0].length).trim();
    const items = choicesMatch[1]
      .split("\n")
      .map(l => l.replace(/^\s*\d+[.)]\s*/, "").trim())
      .filter(Boolean);
    const msgs = [];
    const combined = [before, after].filter(Boolean).join("\n\n");
    if (combined) msgs.push({ type: "assistant", text: combined });
    if (items.length) msgs.push({ type: "choices", items });
    return msgs.length ? msgs : [{ type: "assistant", text }];
  };

  const handleChoiceSelect = React.useCallback((displayIdx, choiceIdx, choiceText) => {
    setChoiceSelections(prev => ({ ...prev, [displayIdx]: choiceIdx }));
    // Submit the choice text as a user message
    const t = choiceText.trim();
    if (!t || loading) return;
    const userMsg = { role: "user", content: t };
    setDisplay(d => [...d, { type: "user", text: t }]);
    abortRef.current = false;
    setLoading(true);
    setActiveTool(null);
    const prompt = buildSystemPrompt(DB, "coordinator", buildDynamicPrompt(agentConfig, DB, "coordinator"));
    runAgent(
      [...messages, userMsg],
      (toolName) => setActiveTool(TOOL_LABELS[toolName] || toolName),
      abortRef,
      abortControllerRef,
      prompt
    ).then(({ text: reply, history }) => {
      setMessages(history);
      setDisplay(d => [...d, ...parseAssistantMessage(reply)]);
    }).catch(err => {
      const msg = err.message;
      const friendly = msg === "ABORTED" ? "Stopped." : msg === "429" ? "Hit the rate limit — give it a moment." : `Something went wrong (${msg}).`;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    }).finally(() => {
      setLoading(false);
      setActiveTool(null);
    });
  }, [loading, messages, agentConfig]);

  const systemPrompt = buildSystemPrompt(DB, "coordinator", buildDynamicPrompt(agentConfig, DB, "coordinator"));

  const submit = React.useCallback(async () => {
    const text = input.trim();
    if (!text || loading) return;
    setInput("");
    const userMsg = { role: "user", content: text };
    setDisplay(d => [...d, { type: "user", text }]);
    abortRef.current = false;
    setLoading(true);
    setActiveTool(null);
    try {
      const { text: reply, history } = await runAgent(
        [...messages, userMsg],
        (toolName) => setActiveTool(TOOL_LABELS[toolName] || toolName),
        abortRef,
        abortControllerRef,
        systemPrompt,
        { model: MODEL, maxTokens: 3000, tools: TOOLS }
      );
      setMessages(history);
      setDisplay(d => [...d, ...parseAssistantMessage(reply)]);
    } catch (err) {
      const msg = err.message;
      const friendly =
        msg === "ABORTED"  ? "Stopped." :
        msg === "429"      ? "Hit the rate limit — give it a moment and try again." :
        msg === "401"      ? "Auth issue with the API — check worker config." :
        msg.startsWith("Agent exceeded") ? `⚠ ${msg}` :
        `Something went wrong (${msg}). Try again?`;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setLoading(false);
      setActiveTool(null);
    }
  }, [input, loading, messages, systemPrompt]);

  const stop = () => { abortRef.current = true; abortControllerRef.current?.abort(); };

  const handleKey = (e) => {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); submit(); }
  };

  const renderText = (text) => {
    return text.split("\n").map((line, i, arr) => {
      const parts = line.split(/(\*\*[^*]+\*\*|`[^`]+`)/g).map((part, j) => {
        if (part.startsWith("**") && part.endsWith("**"))
          return <strong key={j} style={{ color: "#E8E8E8", fontWeight: 600 }}>{part.slice(2,-2)}</strong>;
        if (part.startsWith("`") && part.endsWith("`"))
          return <code key={j} style={{ fontFamily: MONO, fontSize: 11, background: "#252525", padding: "1px 5px", color: "#AAA" }}>{part.slice(1,-1)}</code>;
        return part;
      });
      return <React.Fragment key={i}>{parts}{i < arr.length - 1 && <br/>}</React.Fragment>;
    });
  };

  const isEmpty = display.length === 0;

  return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", background: "#1E1E1E", overflow: "hidden" }}>


      {/* ── Chat Tab ── */}
      {(compactMode || coordTab === "chat") && <>

        {/* Messages */}
        <div style={{ flex: 1, overflowY: "auto", padding: isEmpty ? (isMobile ? "16px 0 8px" : "32px 0 16px") : (isMobile ? "12px 0 8px" : "24px 0 8px") }}>
          {isEmpty && (
            <div style={S.welcome}>
              {/* Orbital animation — 3 dots orbiting a center, embodying "coordination" */}
              <div style={{ position: "relative", width: 56, height: 56, marginBottom: 40, flexShrink: 0 }}>
                <div style={{ position: "absolute", inset: 0, borderRadius: "50%", border: `1px solid #333`, opacity: 0.4 }} />
                {[
                  { delay: "0s",    duration: "6s",   startAngle: 0   },
                  { delay: "-2.4s", duration: "7.8s", startAngle: 120 },
                  { delay: "-4.8s", duration: "9.6s", startAngle: 240 },
                ].map(({ delay, duration, startAngle }, i) => (
                  <span key={i} style={{
                    position: "absolute",
                    top: "50%", left: "50%",
                    width: 7, height: 7,
                    marginTop: -3.5, marginLeft: -3.5,
                    background: C.accent,
                    borderRadius: "50%",
                    transformOrigin: "3.5px 3.5px",
                    animation: `orbit ${duration} ${delay} linear infinite`,
                    transform: `rotate(${startAngle}deg) translateX(20px)`,
                    opacity: 0.85,
                  }} />
                ))}
              </div>
              <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: "#888", marginBottom: 12 }}>Coordinator</div>
              <div style={{ fontFamily: mono, fontSize: 13, color: "#AAA", lineHeight: 1.8, letterSpacing: "0.02em", maxWidth: 380, textAlign: "center", marginBottom: 32 }}>Your operations partner. Ask about any project, build automations, check inventory health, or get a read on the full pipeline.</div>
            </div>
          )}

          {display.map((msg, i) => (
            <div key={i} style={{ maxWidth: isMobile ? "100%" : 680, margin: "0 auto", padding: isMobile ? "4px 12px" : "4px 24px" }}>
              {msg.type === "user" ? (
                <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 2 }}>
                  <div style={{
                    background: "#2D2D2D", border: `1px solid #363636`,
                    padding: "10px 16px", maxWidth: "72%",
                    borderRadius: 10,
                    fontFamily: mono, fontSize: 11, color: "#E8E8E8", lineHeight: 1.7,
                    letterSpacing: "0.02em",
                  }}>{msg.text}</div>
                </div>
              ) : msg.type === "po-analysis" ? (
                <div style={{ display: "flex", gap: 14, alignItems: "flex-start", marginBottom: 2 }}>
                  <div style={{ flexShrink: 0, paddingTop: 12 }}>
                    <svg width="8" height="8" viewBox="0 0 16 16"><path fill={C.accent} d="M8,2 L14,8 L8,14 L2,8 Z"/></svg>
                  </div>
                  <div style={{ flex: 1, paddingTop: 4 }}>
                    <POAnalysisReport report={msg.report} />
                  </div>
                </div>
              ) : msg.type === "inventory-status" ? (
                <div style={{ display: "flex", gap: 14, alignItems: "flex-start", marginBottom: 2 }}>
                  <div style={{ flexShrink: 0, paddingTop: 12 }}>
                    <svg width="8" height="8" viewBox="0 0 16 16"><path fill={C.accent} d="M8,2 L14,8 L8,14 L2,8 Z"/></svg>
                  </div>
                  <div style={{ flex: 1, paddingTop: 4 }}>
                    <InventoryStatusReport data={msg.data} />
                  </div>
                </div>
              ) : msg.type === "report" ? (
                <div style={{ display: "flex", gap: 14, alignItems: "flex-start", marginBottom: 2 }}>
                  <div style={{ flexShrink: 0, paddingTop: 12 }}>
                    <svg width="8" height="8" viewBox="0 0 16 16"><path fill={C.accent} d="M8,2 L14,8 L8,14 L2,8 Z"/></svg>
                  </div>
                  <div style={{ flex: 1, paddingTop: 4 }}>
                    <ReportView vizData={msg.vizData} twoWeeksData={msg.twoWeeksData} poData={msg.poData} weekSummary={msg.weekSummary} generatedAt={msg.generatedAt} />
                  </div>
                </div>
              ) : msg.type === "choices" ? (
                <div style={{ display: "flex", gap: 14, alignItems: "flex-start", marginBottom: 2 }}>
                  <div style={{ flexShrink: 0, paddingTop: 12 }}>
                    <svg width="8" height="8" viewBox="0 0 16 16"><path fill={C.accent} d="M8,2 L14,8 L8,14 L2,8 Z"/></svg>
                  </div>
                  <div style={{ flex: 1, paddingTop: 8 }}>
                    <ChoiceMessage
                      choices={msg.items}
                      selected={choiceSelections[i] ?? null}
                      onSelect={(choiceIdx, choiceText) => handleChoiceSelect(i, choiceIdx, choiceText)}
                    />
                  </div>
                </div>
              ) : (
                <div style={{ display: "flex", gap: 14, alignItems: "flex-start", marginBottom: 2 }}>
                  <div style={{ flexShrink: 0, paddingTop: 12 }}>
                    <svg width="8" height="8" viewBox="0 0 16 16"><path fill={C.accent} d="M8,2 L14,8 L8,14 L2,8 Z"/></svg>
                  </div>
                  <div style={{ fontFamily: mono, fontSize: 11, color: "#AAA", lineHeight: 1.8, paddingTop: 8, flex: 1, letterSpacing: "0.02em" }}>
                    {renderText(msg.text)}
                  </div>
                </div>
              )}
            </div>
          ))}

          {/* Tool activity indicator — matches PM style */}
          {activeTool && (
            <div style={S.toolOuter}>
              <div style={S.toolInner}>
                <span style={S.toolTag}>
                  <span style={S.spinnerSpan}>&#9675;</span>
                  {activeTool}
                </span>
              </div>
            </div>
          )}

          {/* Thinking */}
          {loading && !activeTool && (
            <div style={S.toolOuter}>
              <div style={S.toolInner}>
                <span style={S.toolTag}>
                  <span style={S.spinnerSpan}>&#9675;</span>
                  thinking
                </span>
              </div>
            </div>
          )}

          {/* Stop button */}
          {loading && (
            <div style={{ display: "flex", justifyContent: "center", padding: "4px 24px 0" }}>
              <div style={{ width: "100%", maxWidth: 680, paddingLeft: 40 }}>
                <button
                  onClick={stop}
                  style={{
                    background: "transparent", border: `1px solid ${C.orangeDim}`, color: C.orangeDim,
                    fontFamily: mono, fontSize: 11,
                    padding: "7px 16px", cursor: "pointer", borderRadius: 6,
                    display: "inline-flex", alignItems: "center", gap: 6,
                  }}
                >
                  <span style={{ fontSize: 11 }}>&#9632;</span> stop
                </button>
              </div>
            </div>
          )}
          <div ref={bottomRef} />
        </div>

        {/* Dark input bar — identical to PM */}
        <div style={S.inputArea}>
          <div style={S.inputWrap}>
            <div style={{ display: "flex", gap: 10, alignItems: "center", justifyContent: "center", width: "100%" }}>
              {/* Attachment badge — pill above the input */}
              {(attachment || attachLoading) && (
                <div style={{ marginBottom: 8, display: "flex", justifyContent: "center" }}>
                  {attachment && (
                    <div style={{
                      display: "flex", alignItems: "center", gap: 6,
                      padding: "5px 14px", background: C.dark, borderRadius: 999,
                      fontFamily: FONT, maxWidth: 360,
                    }}>
                      <span style={{ fontSize: 12 }}>{attachment.type === "pdf" ? "📄" : "📊"}</span>
                      <span style={{ fontSize: 11, letterSpacing: "0.1em", color: C.darkText,
                        textTransform: "uppercase", flex: 1, overflow: "hidden",
                        textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                        {attachment.name}
                      </span>
                      <button
                        onClick={() => { setAttachment(null); if (fileRef.current) fileRef.current.value = ""; }}
                        style={{ background: "none", border: "none", cursor: "pointer",
                          color: C.darkMuted, fontSize: 14, lineHeight: 1, padding: "0 2px" }}>
                        ×
                      </button>
                    </div>
                  )}
                  {attachLoading && !attachment && (
                    <span style={{ fontSize: 11, letterSpacing: "0.12em", color: C.accent, textTransform: "uppercase" }}>Reading file…</span>
                  )}
                </div>
              )}
              <div style={{ ...S.inputBox, flex: 1 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, width: "100%" }}>
                  {/* Hidden file input */}
                  <input
                    ref={fileRef}
                    type="file"
                    accept=".pdf,.csv,.txt,.tsv,.md,.json,.xlsx,.xls,.xlsm,.docx,.doc"
                    style={{ display: "none" }}
                    onChange={async (e) => {
                      const file = e.target.files && e.target.files[0];
                      if (!file) return;
                      setAttachLoading(true);
                      const result = await parseAttachment(file);
                      setAttachLoading(false);
                      if (result.error) {
                        setDisplay(d => [...d, { type: "assistant", text: "Cannot attach file: " + result.error }]);
                      } else {
                        setAttachment(result);
                      }
                    }}
                  />
                  {/* Paperclip */}
                  <button
                    onClick={() => fileRef.current && fileRef.current.click()}
                    disabled={loading || attachLoading}
                    title="Attach file (PDF, CSV, Excel, Word)"
                    style={{
                      background: "none", border: "none", cursor: loading ? "default" : "pointer",
                      color: C.accent, fontSize: 16, lineHeight: 1, padding: "0 2px",
                      flexShrink: 0, alignSelf: "center",
                      opacity: loading || attachLoading ? 0.4 : 1, transition: "color 0.15s",
                    }}
                  >
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                      <path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/>
                    </svg>
                  </button>
                  <textarea
                    ref={textareaRef}
                    style={{ ...S.textarea, flex: 1 }}
                    value={input}
                    onChange={handleInput}
                    onKeyDown={handleKey}
                    placeholder="Ask anything, or describe what you need done…"
                    rows={1}
                    disabled={loading}
                  />
                  <button
                    style={S.sendBtn((!!input.trim() || !!attachment) && !loading)}
                    onClick={submit}
                    disabled={(!input.trim() && !attachment) || loading}
                  >
                    ↑
                  </button>
                </div>
              </div>

              {/* Reset button */}
              <button
                onClick={() => { setMessages([]); setDisplay([]); setInput(""); setAttachment(null); }}
                title="Reset conversation"
                style={{
                  width: 36, height: 36, border: "none", borderRadius: "50%",
                  background: C.accent, color: "#fff",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  cursor: "pointer", transition: "background 0.15s", outline: "none", flexShrink: 0,
                }}
                onMouseEnter={e => e.currentTarget.style.background = C.accentDim}
                onMouseLeave={e => e.currentTarget.style.background = C.accent}
              >
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
                  <polyline points="1 4 1 10 7 10"/>
                  <path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/>
                </svg>
              </button>
            </div>
            <div style={S.hint}>Enter to send · Shift+Enter for new line</div>
          </div>
        </div>

      </>}

      {/* ── Automations Tab ── */}
      {coordTab === "automations" && (
       <AutomationsPanel mono={mono} col={C} onNotify={onNotify} />
      )}
      {coordTab === "calendar" && (
        <CalendarTab />
      )}
    </div>
  );
}

// ─── CALENDAR PAGE — 6-MONTH GRID ─────────────────────────────────────────────
// ── Google Calendar OAuth helpers ────────────────────────────────────────────
// Paste your Google OAuth 2.0 Client ID below (from console.cloud.google.com).
// Authorized JavaScript origins must include your app's domain.
const GCAL_CLIENT_ID = "142737094102-490gsoedukbgpjf4odhpoou8upvalepa.apps.googleusercontent.com";
const GCAL_SCOPE  = "https://www.googleapis.com/auth/calendar.readonly";
const GMAIL_SCOPE = "https://www.googleapis.com/auth/gmail.readonly";

function requestGmailToken(clientId) {
  return new Promise(resolve => {
    const client = window.google.accounts.oauth2.initTokenClient({
      client_id: clientId,
      scope: GMAIL_SCOPE,
      callback: resp => resolve(resp.error ? null : resp),
    });
    client.requestAccessToken({ prompt: "" });
  });
}

async function fetchGmailMessages(accessToken, maxResults = 25) {
  const headers = { Authorization: `Bearer ${accessToken}` };

  // List recent messages (unread first, then read)
  const listRes = await fetch(
    `https://www.googleapis.com/gmail/v1/users/me/messages?maxResults=${maxResults}&q=in:inbox`,
    { headers }
  );
  const listData = await listRes.json();
  if (listData.error) throw new Error(listData.error.message || "Gmail list failed");
  const ids = (listData.messages || []).map(m => m.id);
  if (!ids.length) return [];

  // Fetch each message in parallel (format=metadata for speed)
  const msgs = await Promise.all(ids.map(async id => {
    try {
      const r = await fetch(
        `https://www.googleapis.com/gmail/v1/users/me/messages/${id}?format=metadata&metadataHeaders=From&metadataHeaders=Subject&metadataHeaders=Date`,
        { headers }
      );
      const d = await r.json();
      const hdrs = (d.payload?.headers || []).reduce((acc, h) => { acc[h.name] = h.value; return acc; }, {});
      const isUnread = (d.labelIds || []).includes("UNREAD");
      // Decode snippet (already plain text in Gmail API)
      return {
        id,
        from:    hdrs.From    || "",
        subject: hdrs.Subject || "(no subject)",
        date:    hdrs.Date    || "",
        snippet: d.snippet    || "",
        unread:  isUnread,
        labels:  d.labelIds   || [],
      };
    } catch { return null; }
  }));
  return msgs.filter(Boolean);
}

async function loadGIS() {
  if (window.google?.accounts?.oauth2) return;
  await new Promise((res, rej) => {
    const s = document.createElement("script");
    s.src = "https://accounts.google.com/gsi/client";
    s.onload = res; s.onerror = rej;
    document.head.appendChild(s);
  });
}

function requestGCalToken(clientId) {
  return new Promise(resolve => {
    const client = window.google.accounts.oauth2.initTokenClient({
      client_id: clientId,
      scope: GCAL_SCOPE,
      callback: resp => resolve(resp.error ? null : resp),
    });
    client.requestAccessToken({ prompt: "" });
  });
}

async function fetchGCalEvents(accessToken, timeMinISO, timeMaxISO) {
  const headers = { Authorization: `Bearer ${accessToken}` };

  // Fetch calendar list to get names + background colors
  const calListRes = await fetch(
    "https://www.googleapis.com/calendar/v3/users/me/calendarList",
    { headers }
  );
  const calListData = await calListRes.json();
  const calendars = (calListData.items || []).slice(0, 8); // cap at 8 calendars

  const allEvs = [];
  await Promise.all(calendars.map(async cal => {
    try {
      const res = await fetch(
        `https://www.googleapis.com/calendar/v3/calendars/${encodeURIComponent(cal.id)}/events` +
        `?timeMin=${timeMinISO}&timeMax=${timeMaxISO}&singleEvents=true&orderBy=startTime&maxResults=250`,
        { headers }
      );
      const data = await res.json();
      for (const ev of data.items || []) {
        if (!ev.summary) continue;
        const startRaw = ev.start?.date || ev.start?.dateTime?.slice(0, 10);
        if (!startRaw) continue;
        // All-day end in GCal is exclusive — subtract one day
        let endRaw = ev.end?.date
          ? (() => { const d = new Date(ev.end.date); d.setDate(d.getDate() - 1); return d.toISOString().slice(0, 10); })()
          : (ev.end?.dateTime?.slice(0, 10) || startRaw);
        if (endRaw < startRaw) endRaw = startRaw;
        allEvs.push({
          id: ev.id,
          name: ev.summary,
          startRaw, endRaw,
          source: "gcal",
          calName: cal.summary || "",
          color: cal.backgroundColor || "#4285F4",
        });
      }
    } catch (_) { /* skip failed calendars silently */ }
  }));
  return allEvs;
}

// ── Week-row event layout: assign swim-lanes so spans don't overlap ───────────
// Returns { items: [{ev, lane, colStart, colSpan, isStart, isEnd}], laneCount }
function layoutWeekRow(allEvents, weekDays) {
  // weekDays: array of 7 dateStrings (some may be null for padding)
  const validDays = weekDays.filter(Boolean);
  if (!validDays.length) return { items: [], laneCount: 0 };
  const ws = validDays[0], we = validDays[validDays.length - 1];

  // Collect events that touch this week
  const overlapping = allEvents
    .filter(ev => ev.startRaw <= we && ev.endRaw >= ws)
    .sort((a, b) => {
      if (a.startRaw !== b.startRaw) return a.startRaw < b.startRaw ? -1 : 1;
      // Longer spans first (so they claim earlier lanes)
      const aDays = (new Date(a.endRaw) - new Date(a.startRaw));
      const bDays = (new Date(b.endRaw) - new Date(b.startRaw));
      return bDays - aDays;
    });

  // Greedy lane assignment: track the latest endRaw per lane
  const laneEnd = [];
  const placed = overlapping.map(ev => {
    const visStart = ev.startRaw < ws ? ws : ev.startRaw;
    const visEnd   = ev.endRaw   > we ? we : ev.endRaw;
    let lane = laneEnd.findIndex(e => e < visStart);
    if (lane === -1) lane = laneEnd.length;
    laneEnd[lane] = visEnd;

    const colStart = weekDays.indexOf(visStart);
    const colEnd   = weekDays.indexOf(visEnd);
    const colSpan  = (colEnd === -1 ? 6 : colEnd) - (colStart === -1 ? 0 : colStart) + 1;
    return {
      ev,
      lane,
      colStart: colStart === -1 ? 0 : colStart,
      colSpan:  Math.max(1, colSpan),
      isStart: ev.startRaw >= ws,
      isEnd:   ev.endRaw   <= we,
    };
  });

  return { items: placed, laneCount: laneEnd.length };
}

function CalendarTab() {
  const { useState: us, useEffect: ue, useMemo: um, useCallback: uc, useRef: ur } = React;
  const mono = FONT;
  const sans = "'Outfit','DM Sans',sans-serif";
  const MONTHS_S = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const MONTHS_L = ["January","February","March","April","May","June","July","August","September","October","November","December"];

  // ── View config ──────────────────────────────────────────────────────────────
  const VIEWS = { "7d": { days: 7, dayW: 80 }, "30d": { days: 30, dayW: 28 }, "90d": { days: 90, dayW: 11 }, "6mo": { days: 180, dayW: 5 } };
  const LEFT_W  = 240;
  const ROW_H   = 58;
  const HDR_H1  = 22; // month row
  const HDR_H2  = 26; // day row
  const HANDLE_W = 6;

  const PHASE_META = [
    { key: "design",     label: "Design",     color: C.orange, keywords: ["design","creative","proof","lock","engineer"] },
    { key: "production", label: "Production", color: C.accent, keywords: ["production","manufactur","assembly","build"] },
    { key: "shipping",   label: "Shipping",   color: C.green, keywords: ["ship","transit","freight","deliver"] },
  ];
  // ── Date marker colors (fixed, not risk-overridden) ────────────────────────
  const MARKER = {
    targetInHands:  C.orange,    // orange — target in-hands diamond
    actualInHands:  C.orange,    // orange — actual in-hands circle
    delivered:      C.accent,    // wasabi — delivered diamond outline
  };

  // ── State ────────────────────────────────────────────────────────────────────
  const [view,         setView]         = us("30d");
  const [offset,       setOffset]       = us(0);
  const [projects,     setProjects]     = us([]);
  const [loading,      setLoading]      = us(true);
  const [err,          setErr]          = us(null);
  const [detailProj,   setDetailProj]   = us(null);  // project in edit panel
  const [editFields,   setEditFields]   = us({});
  const [saving,       setSaving]       = us(false);
  const [saveMsg,      setSaveMsg]      = us(null);
  const [filterOpen,   setFilterOpen]   = us(false);
  const [statusFilt,   setStatusFilt]   = us([]);
  const [vendorFilt,   setVendorFilt]   = us([]);
  const [gcalEnabled,  setGcalEnabled]  = us(false);
  const [gcalToken,    setGcalToken]    = us(null);
  const [gcalEvs,      setGcalEvs]      = us([]);
  const [gcalLoading,  setGcalLoading]  = us(false);
  const [gcalError,    setGcalError]    = us(null);
  const [bulkSel,      setBulkSel]      = us(new Set());
  const [bulkDays,     setBulkDays]     = us("7");
  const [hovRow,       setHovRow]       = us(null);
  const [tooltip,      setTooltip]      = us(null);

  const dragRef     = ur(null);
  const scrollRef   = ur(null);
  const projectsRef = ur([]);           // always-current projects for mouseup handler
  const today = um(() => { const d = new Date(); d.setHours(0,0,0,0); return d; }, []);

  const { days: totalDays, dayW } = VIEWS[view];
  projectsRef.current = projects;       // sync ref every render

  const viewStart = um(() => {
    const d = new Date(today);
    d.setDate(d.getDate() + offset - Math.floor(totalDays * 0.1));
    return d;
  }, [today, offset, totalDays]);

  const ds = d => { const D = typeof d === "string" ? new Date(d+"T00:00:00") : d; return D.toISOString().slice(0,10); };
  const dateToX = uc(str => { if (!str) return -9999; const d = new Date(str+"T00:00:00"); return Math.round((d - viewStart) / 86400000) * dayW; }, [viewStart, dayW]);
  const xToDate = uc(x => { const d = new Date(viewStart); d.setDate(d.getDate() + Math.round(x / dayW)); return ds(d); }, [viewStart, dayW]);
  const shiftDate = (str, days) => { if (!str) return str; const d = new Date(str+"T00:00:00"); d.setDate(d.getDate() + days); return ds(d); };

  // ── Fetch projects ───────────────────────────────────────────────────────────
  const fetchProjects = uc(async () => {
    setLoading(true); setErr(null);
    try {
      const pages = await queryAll(DB.projects);
      const parsed = pages.map(p => {
        const props = p.properties || {};
        let name = "Untitled";
        for (const v of Object.values(props)) {
          if (v.type === "title" && v.title?.[0]?.plain_text) { name = v.title[0].plain_text; break; }
        }
        const sProp = props.Status;
        const status = sProp?.select?.name || sProp?.status?.name || "";
        const vProp = props.Vendor || props.vendor;
        const vendor = vProp ? (readProp(vProp) || "") : "";

        // Phase field detection: store fieldName so we can write back
        const phases = { design: null, production: null, shipping: null };
        let targetDate = "", targetField = "";
        const allDateFields = {};

        for (const [k, v] of Object.entries(props)) {
          if (v.type !== "date" || !v.date) continue;
          const s = v.date.start?.slice(0,10) || "";
          const e = v.date.end?.slice(0,10) || "";
          allDateFields[k] = { start: s, end: e };
          const kl = k.toLowerCase();
          for (const ph of PHASE_META) {
            if (!phases[ph.key] && ph.keywords.some(kw => kl.includes(kw))) {
              phases[ph.key] = { fieldName: k, start: s, end: e || s };
            }
          }
          // Target in-hands: "target" / "in-hands" / "due"
          if (!targetDate && (kl.includes("target") || kl.includes("in-hands") || kl.includes("in hands") || kl.includes("due"))) {
            targetDate = s; targetField = k;
          }
          // Actual in-hands
          if (kl.includes("actual") && (kl.includes("hand") || kl.includes("receipt"))) {
            allDateFields.__actualInHands = s;
          }
          // Delivered
          if (kl.includes("deliver")) {
            allDateFields.__delivered = s;
          }
        }

        if (!targetDate) targetDate = phases.shipping?.end || phases.production?.end || phases.design?.end || "";

        const targetD = targetDate ? new Date(targetDate+"T00:00:00") : null;
        const isOverdue = targetD && targetD < today;
        const isAtRisk  = targetD && !isOverdue && targetD <= new Date(today.getTime() + 7*86400000);

        const actualInHands = allDateFields.__actualInHands || "";
          const delivered     = allDateFields.__delivered || "";
          return { pageId: p.id, name, status, vendor, targetDate, targetField, phases, allDateFields, isOverdue, isAtRisk, actualInHands, delivered };
      }).filter(p => !["Delivered","Cancelled"].includes(p.status));

      parsed.sort((a, b) => {
        if (!a.targetDate && !b.targetDate) return 0;
        if (!a.targetDate) return 1;
        if (!b.targetDate) return -1;
        return a.targetDate < b.targetDate ? -1 : 1;
      });
      setProjects(parsed);
    } catch(e) { setErr(e.message); }
    setLoading(false);
  }, [today]);

  ue(() => { fetchProjects(); }, [fetchProjects]);

  // ── GCal ─────────────────────────────────────────────────────────────────────
  const connectGCal = uc(async () => {
    if (!GCAL_CLIENT_ID) { setGcalError("GCAL_CLIENT_ID is not set. Paste your Google OAuth Client ID into the constant at the top of ProductionPM.jsx."); return; }
    setGcalLoading(true); setGcalError(null);
    try {
      await loadGIS();
      const resp = await requestGCalToken(GCAL_CLIENT_ID);
      if (!resp) { setGcalError("Authorization cancelled."); setGcalLoading(false); return; }
      setGcalToken(resp.access_token);
    } catch(e) { setGcalError(e.message); setGcalLoading(false); }
  }, []);

  ue(() => {
    if (!gcalToken || !gcalEnabled) return;
    setGcalLoading(true);
    const min = viewStart.toISOString();
    const end = new Date(viewStart); end.setDate(end.getDate() + totalDays);
    fetchGCalEvents(gcalToken, min, end.toISOString())
      .then(evs => { setGcalEvs(evs); setGcalLoading(false); })
      .catch(e  => { setGcalError(e.message); setGcalLoading(false); });
  }, [gcalToken, gcalEnabled, viewStart, totalDays]);

  // ── Filters ──────────────────────────────────────────────────────────────────
  const allStatuses = um(() => [...new Set(projects.map(p => p.status).filter(Boolean))], [projects]);
  const allVendors  = um(() => [...new Set(projects.map(p => p.vendor).filter(Boolean))], [projects]);
  const filtered    = um(() => projects.filter(p => {
    if (statusFilt.length && !statusFilt.includes(p.status)) return false;
    if (vendorFilt.length && !vendorFilt.includes(p.vendor)) return false;
    return true;
  }), [projects, statusFilt, vendorFilt]);

  // ── Timeline header data ─────────────────────────────────────────────────────
  const dayHeaders = um(() => Array.from({ length: totalDays }, (_,i) => {
    const d = new Date(viewStart); d.setDate(d.getDate() + i); return d;
  }), [viewStart, totalDays]);

  const monthGroups = um(() => {
    const g = []; let cur = null;
    dayHeaders.forEach((d, i) => {
      const key = `${d.getFullYear()}-${d.getMonth()}`;
      if (!cur || cur.key !== key) { if (cur) g.push(cur); cur = { key, label: MONTHS_S[d.getMonth()] + " " + d.getFullYear(), start: i, count: 1 }; }
      else cur.count++;
    });
    if (cur) g.push(cur);
    return g;
  }, [dayHeaders]);

  const todayX  = um(() => Math.round((today - viewStart) / 86400000) * dayW, [today, viewStart, dayW]);
  const timelineW = totalDays * dayW;

  // ── Drag ─────────────────────────────────────────────────────────────────────
  const onBarMouseDown = (e, projIdx, type, phaseKey) => {
    if (e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    const proj = filtered[projIdx];
    dragRef.current = { projIdx, type, phaseKey, altKey: e.altKey, startX: e.clientX, origProj: JSON.parse(JSON.stringify(proj)) };
  };

  ue(() => {
    const onMove = (e) => {
      if (!dragRef.current) return;
      const { projIdx, type, phaseKey, altKey, startX, origProj } = dragRef.current;
      const dDays = Math.round((e.clientX - startX) / dayW);
      if (dDays === dragRef.current._lastDays) return;
      dragRef.current._lastDays = dDays;

      setProjects(prev => {
        const next = [...prev];
        const gi = prev.findIndex(p => p.pageId === origProj.pageId);
        if (gi === -1) return prev;
        const p = { ...next[gi], phases: { ...next[gi].phases } };
        const op = origProj.phases;

        const shiftPhase = (key, days) => {
          if (!op[key]) return;
          p.phases[key] = { ...op[key], start: shiftDate(op[key].start, days), end: shiftDate(op[key].end, days) };
        };

        if (type === "move" && !altKey) {
          ["design","production","shipping"].forEach(k => shiftPhase(k, dDays));
          p.targetDate = shiftDate(origProj.targetDate, dDays);
        } else if (type === "move" && altKey) {
          shiftPhase(phaseKey, dDays);
        } else if (type === "resize-start") {
          if (op[phaseKey]) p.phases[phaseKey] = { ...op[phaseKey], start: shiftDate(op[phaseKey].start, dDays) };
        } else if (type === "resize-end") {
          if (op[phaseKey]) p.phases[phaseKey] = { ...op[phaseKey], end: shiftDate(op[phaseKey].end, dDays) };
        }
        next[gi] = p;
        return next;
      });
    };

    const onUp = async () => {
      if (!dragRef.current) return;
      const { projIdx, origProj } = dragRef.current;
      dragRef.current = null;
      const latest = projectsRef.current;       // always-current via ref
      const gi = latest.findIndex(p => p.pageId === origProj.pageId);
      if (gi === -1) return;
      const proj = latest[gi];
      // Write changed phases back to Notion
      const properties = {};
      for (const ph of PHASE_META) {
        const cur = proj.phases[ph.key];
        const orig = origProj.phases[ph.key];
        if (!cur || !orig) continue;
        if (cur.start !== orig.start || cur.end !== orig.end) {
          properties[cur.fieldName] = { date: { start: cur.start, end: cur.end !== cur.start ? cur.end : null } };
        }
      }
      if (proj.targetDate !== origProj.targetDate && proj.targetField) {
        properties[proj.targetField] = { date: { start: proj.targetDate, end: null } };
      }
      if (Object.keys(properties).length) {
        try {
          await fetch(`${WORKER_URL}/page/${proj.pageId}`, {
            method: "PATCH", headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ properties }),
          });
        } catch(e) { console.error("Save error:", e); }
      }
    };

    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
    return () => { document.removeEventListener("mousemove", onMove); document.removeEventListener("mouseup", onUp); };
  }, [projects, filtered, dayW]);

  // ── Open detail panel ────────────────────────────────────────────────────────
  const openDetail = (proj) => {
    setDetailProj(proj);
    // Populate editFields from allDateFields + status + vendor
    const fields = {};
    for (const [k, v] of Object.entries(proj.allDateFields)) fields[k] = { ...v };
    setEditFields({ ...fields, _status: proj.status, _vendor: proj.vendor });
    setSaveMsg(null);
  };

  const saveDetail = async () => {
    setSaving(true); setSaveMsg(null);
    try {
      const properties = {};
      for (const [k, v] of Object.entries(editFields)) {
        if (k.startsWith("_")) continue;
        const orig = detailProj.allDateFields[k];
        if (v.start !== orig?.start || v.end !== orig?.end) {
          properties[k] = { date: { start: v.start || null, end: (v.end && v.end !== v.start) ? v.end : null } };
        }
      }
      if (editFields._status !== detailProj.status) {
        properties.Status = { select: { name: editFields._status } };
      }
      if (Object.keys(properties).length) {
        await fetch(`${WORKER_URL}/page/${detailProj.pageId}`, {
          method: "PATCH", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ properties }),
        });
        setSaveMsg("Saved ✓");
        await fetchProjects();
        setDetailProj(null);
      } else {
        setSaveMsg("No changes.");
      }
    } catch(e) { setSaveMsg("Error: " + e.message); }
    setSaving(false);
  };

  // ── Bulk reschedule ──────────────────────────────────────────────────────────
  const applyBulk = async () => {
    const n = parseInt(bulkDays, 10);
    if (!n || bulkSel.size === 0) return;
    const selected = projects.filter(p => bulkSel.has(p.pageId));
    for (const proj of selected) {
      const properties = {};
      for (const ph of PHASE_META) {
        const cur = proj.phases[ph.key];
        if (!cur) continue;
        properties[cur.fieldName] = { date: { start: shiftDate(cur.start, n), end: shiftDate(cur.end, n) !== shiftDate(cur.start, n) ? shiftDate(cur.end, n) : null } };
      }
      if (proj.targetField) properties[proj.targetField] = { date: { start: shiftDate(proj.targetDate, n), end: null } };
      await fetch(`${WORKER_URL}/page/${proj.pageId}`, {
        method: "PATCH", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties }),
      });
    }
    setBulkSel(new Set());
    fetchProjects();
  };

  // ── Render phase bar ─────────────────────────────────────────────────────────
  const PhaseBars = ({ proj, projIdx }) => {
    const PILL_H = 34;
    const cy     = ROW_H / 2;
    const riskColor = proj.isOverdue ? "#C0392B" : proj.isAtRisk ? "#E67E22" : null;
    const fmtRange = (s, e) => {
      if (!s) return "";
      const p = d => { const dt = new Date(d+"T00:00:00"); return String(dt.getDate()).padStart(2,"0") + " " + MONTHS_S[dt.getMonth()].toUpperCase(); };
      return s === e ? p(s) : p(s) + " - " + p(e);
    };

    // Build list of visible phases with pixel coords
    const bars = PHASE_META.map(ph => {
      const d = proj.phases[ph.key];
      if (!d?.start) return null;
      const x1 = dateToX(d.start);
      const x2 = dateToX(d.end) + dayW;
      const w  = Math.max(dayW, x2 - x1);
      if (x1 + w < 0 || x1 > timelineW) return null;
      return { ph, d, x1, x2, w, color: riskColor || ph.color };
    }).filter(Boolean);

    if (!bars.length) return null;

    // Sort by start position
    bars.sort((a, b) => a.x1 - b.x1);

    // Unique gradient ID per project
    const gid = `pg-${projIdx}`;

    return (
      <React.Fragment>
        {bars.map((bar, bi) => {
          const { ph, d, x1, w, color } = bar;
          const nextBar = bars[bi + 1];
          const isPill  = w > 48;
          const showLabel = w > 80;

          // Check adjacency — does this bar's right edge meet the next bar's left edge?
          const blendW = 28; // px overlap for gradient bleed
          const adjRight = nextBar && Math.abs((x1 + w) - nextBar.x1) < blendW + 2;

          const gradId = `${gid}-${bi}`;

          if (isPill) {
            return (
              <React.Fragment key={ph.key}>
                <svg
                  style={{ position:"absolute", left: x1, top: cy - PILL_H/2,
                    overflow:"visible", zIndex:3, pointerEvents:"none",
                    filter:"drop-shadow(0 2px 4px rgba(0,0,0,0.3))" }}
                  width={w} height={PILL_H}
                >
                  <defs>
                    {adjRight && (
                      <linearGradient id={gradId} x1="0" x2="1" y1="0" y2="0">
                        <stop offset="70%" stopColor={color}/>
                        <stop offset="100%" stopColor={nextBar.color}/>
                      </linearGradient>
                    )}
                  </defs>
                  <rect
                    x={0} y={0} width={w} height={PILL_H}
                    rx={PILL_H / 2} ry={PILL_H / 2}
                    fill={adjRight ? `url(#${gradId})` : color}
                  />
                </svg>
                {/* Interaction + label layer — z-index 6 so text renders above markers */}
                <div
                  onMouseDown={e => onBarMouseDown(e, projIdx, "move", ph.key)}
                  onClick={e => { if (Math.abs(e.clientX - (dragRef.current?.startX || e.clientX)) < 4) openDetail(proj); }}
                  onMouseEnter={() => setTooltip({ text: `${ph.label}`, sub: `${d.start}  →  ${d.end}`, barColor: color })}
                  onMouseLeave={() => setTooltip(null)}
                  style={{
                    position:"absolute", left: x1, top: cy - PILL_H/2,
                    width: w, height: PILL_H,
                    display:"flex", alignItems:"center",
                    cursor:"grab", userSelect:"none", zIndex:6, overflow:"hidden",
                    borderRadius: PILL_H / 2,
                  }}
                >
                  {showLabel && (
                    <span style={{
                      fontFamily: sans, fontSize: 11, fontWeight: 700,
                      color: "#fff",
                      paddingLeft: PILL_H / 2,
                      paddingRight: 8,
                      whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis",
                      textShadow: "0 1px 3px rgba(0,0,0,0.4)",
                      pointerEvents:"none", letterSpacing: 0.5,
                    }}>{fmtRange(d.start, d.end)}</span>
                  )}
                  {/* Resize handles */}
                  <div onMouseDown={e=>{e.stopPropagation();onBarMouseDown(e,projIdx,"resize-start",ph.key);}}
                    style={{position:"absolute",left:0,top:0,width:10,height:"100%",cursor:"col-resize",zIndex:7}}/>
                  <div onMouseDown={e=>{e.stopPropagation();onBarMouseDown(e,projIdx,"resize-end",ph.key);}}
                    style={{position:"absolute",right:0,top:0,width:10,height:"100%",cursor:"col-resize",zIndex:7}}/>
                </div>
              </React.Fragment>
            );
          } else {
            // Narrow: line + dots
            const DOT = 10;
            const LINE_H = 5;
            return (
              <React.Fragment key={ph.key}>
                <div
                  onMouseDown={e => onBarMouseDown(e, projIdx, "move", ph.key)}
                  onMouseEnter={() => setTooltip({ text: `${ph.label}`, sub: `${d.start}  →  ${d.end}`, barColor: color })}
                  onMouseLeave={() => setTooltip(null)}
                  style={{
                    position:"absolute", left: x1 + DOT/2, top: cy - LINE_H/2,
                    width: Math.max(1, w - DOT), height: LINE_H,
                    background: color, cursor:"grab", userSelect:"none", zIndex:5,
                  }}
                />
                <div onMouseDown={e=>onBarMouseDown(e,projIdx,"resize-start",ph.key)}
                  style={{position:"absolute",left:x1,top:cy-DOT/2,
                    width:DOT,height:DOT,borderRadius:"50%",background:color,cursor:"col-resize",zIndex:6,
                    boxShadow:"0 1px 4px rgba(0,0,0,0.3)"}}/>
                <div onMouseDown={e=>onBarMouseDown(e,projIdx,"resize-end",ph.key)}
                  style={{position:"absolute",left:x1+w-DOT,top:cy-DOT/2,
                    width:DOT,height:DOT,borderRadius:"50%",background:color,cursor:"col-resize",zIndex:6,
                    boxShadow:"0 1px 4px rgba(0,0,0,0.3)"}}/>
              </React.Fragment>
            );
          }
        })}
      </React.Fragment>
    );
  };


  // ── Render ───────────────────────────────────────────────────────────────────
  return (
    <div style={{ flex:1, display:"flex", flexDirection:"column", background: "#1E1E1E", overflow:"hidden", position:"relative" }}>

      {/* ── Top toolbar ── */}
      <div style={{ flexShrink:0, borderBottom:"1px solid #333", background:"#1A1A1A",
        display:"flex", alignItems:"center", justifyContent:"space-between",
        padding: "0 16px", height: 46, gap: 12 }}>

        {/* Left: nav + view toggle */}
        <div style={{ display:"flex", alignItems:"center", gap: 8 }}>
          {[{l:"←",a:()=>setOffset(o=>o-Math.floor(totalDays*0.5))},{l:"Today",a:()=>setOffset(0)},{l:"→",a:()=>setOffset(o=>o+Math.floor(totalDays*0.5))}].map(({l,a})=>(
            <button key={l} onClick={a} style={{ background:"none", border:`1px solid ${C.darkBorder}`,
              padding:"5px 14px", fontFamily: "'Outfit',sans-serif", fontSize: 12, fontWeight: 500,
              color: C.darkMuted, cursor:"pointer", outline:"none", borderRadius: 999,
              transition:"all 0.1s",
            }}
            onMouseEnter={e=>{e.currentTarget.style.borderColor=C.accent;e.currentTarget.style.color=C.accent;}}
            onMouseLeave={e=>{e.currentTarget.style.borderColor=C.darkBorder;e.currentTarget.style.color=C.darkMuted;}}>{l}</button>
          ))}
          <div style={{ display:"flex", marginLeft: 4 }}>
            {Object.keys(VIEWS).map(v=>(
              <button key={v} onClick={()=>setView(v)} style={{
                background: view===v ? C.accent : "none",
                border: `1px solid ${view===v ? C.accent : C.darkBorder}`,
                padding:"5px 14px", fontFamily: "'Outfit',sans-serif", fontSize: 12, fontWeight: view===v ? 600 : 400,
                color: view===v ? "#fff" : C.darkMuted,
                cursor:"pointer", outline:"none", borderRadius: 999, transition:"all 0.1s",
              }}>{v}</button>
            ))}
          </div>
          <button onClick={fetchProjects} style={{ background:"none", border:`1px solid ${C.darkBorder}`, padding:"5px 10px",
            fontFamily: "'Outfit',sans-serif", fontSize: 13, color: C.darkMuted, cursor:"pointer", outline:"none",
            borderRadius: 999 }}
            onMouseEnter={e=>{e.currentTarget.style.color=C.accent;}}
            onMouseLeave={e=>{e.currentTarget.style.color=C.darkMuted;}}>↻</button>
        </div>

        {/* Right: status + filter */}
        <div style={{ display:"flex", alignItems:"center", gap:10 }}>
          {loading && <span style={{ fontFamily:sans, fontSize:12, color: C.accent }}>Loading…</span>}
          {/* Phase legend */}
          {PHASE_META.map(ph=>(
            <div key={ph.key} style={{ display:"flex", alignItems:"center", gap:4 }}>
              <div style={{ width:10, height:3, background: ph.color, borderRadius:2 }}/>
              <span style={{ fontFamily:sans, fontSize:11, fontWeight:500, color: C.darkMuted }}>{ph.label}</span>
            </div>
          ))}
          {(statusFilt.length||vendorFilt.length) > 0 && (
            <div style={{ width:7, height:7, borderRadius:"50%", background: C.accent }} title="Filters active"/>
          )}
          {/* ── Google Calendar connect/disconnect ── */}
          {gcalError && (
            <span style={{ fontFamily:"'Outfit',sans-serif", fontSize:11, color:"#B84040" }}>{gcalError}</span>
          )}
          {!gcalToken ? (
            <button
              onClick={() => connectGCal().then(() => setGcalEnabled(true))}
              disabled={gcalLoading}
              style={{ background:"none", border:`1px solid ${C.darkBorder}`,
                padding:"5px 12px", fontFamily:"'Outfit',sans-serif", fontSize:12, fontWeight:500,
                color: C.darkMuted, cursor: gcalLoading ? "default" : "pointer",
                outline:"none", transition:"all 0.1s", borderRadius:999,
                display:"flex", alignItems:"center", gap:6, opacity: gcalLoading ? 0.6 : 1 }}
              onMouseEnter={e=>{ if(!gcalLoading){e.currentTarget.style.borderColor=C.accent;e.currentTarget.style.color=C.accent;} }}
              onMouseLeave={e=>{e.currentTarget.style.borderColor=C.darkBorder;e.currentTarget.style.color=C.darkMuted;}}>
              <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>
              </svg>
              {gcalLoading ? "Connecting…" : "Connect Calendar"}
            </button>
          ) : (
            <div style={{ display:"flex", alignItems:"center", gap:6 }}>
              <button
                onClick={() => setGcalEnabled(e => !e)}
                style={{ background: gcalEnabled ? `${C.accent}18` : "none",
                  border:`1px solid ${gcalEnabled ? C.accent : C.darkBorder}`,
                  padding:"5px 12px", fontFamily:"'Outfit',sans-serif", fontSize:12, fontWeight: gcalEnabled ? 600 : 400,
                  color: gcalEnabled ? C.accent : C.darkMuted,
                  cursor:"pointer", outline:"none", borderRadius:999, transition:"all 0.1s",
                  display:"flex", alignItems:"center", gap:6 }}>
                <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                  <rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>
                </svg>
                Calendar {gcalEnabled ? "On" : "Off"}
              </button>
              <button
                onClick={() => { setGcalToken(null); setGcalEvs([]); setGcalEnabled(false); }}
                title="Disconnect Google Calendar"
                style={{ background:"none", border:`1px solid ${C.darkBorder}`,
                  padding:"5px 8px", fontFamily:"'Outfit',sans-serif", fontSize:11,
                  color: C.darkMuted, cursor:"pointer", outline:"none", borderRadius:999,
                  display:"flex", alignItems:"center" }}
                onMouseEnter={e=>{e.currentTarget.style.borderColor="#B84040";e.currentTarget.style.color="#B84040";}}
                onMouseLeave={e=>{e.currentTarget.style.borderColor=C.darkBorder;e.currentTarget.style.color=C.darkMuted;}}>
                <svg width="10" height="10" viewBox="0 0 12 12" fill="none">
                  <line x1="1" y1="1" x2="11" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
                  <line x1="11" y1="1" x2="1" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
                </svg>
              </button>
            </div>
          )}

          <button onClick={()=>setFilterOpen(true)} style={{ background:"none", border:`1px solid ${C.darkBorder}`,
            padding:"5px 14px", fontFamily:"'Outfit',sans-serif", fontSize:12, fontWeight:500,
            color: C.darkMuted, cursor:"pointer", outline:"none", transition:"all 0.1s", borderRadius:999,
            display:"flex", alignItems:"center", gap:6 }}
            onMouseEnter={e=>{e.currentTarget.style.borderColor=C.accent;e.currentTarget.style.color=C.accent;}}
            onMouseLeave={e=>{e.currentTarget.style.borderColor=C.darkBorder;e.currentTarget.style.color=C.darkMuted;}}>
            <svg width="12" height="10" viewBox="0 0 12 10" fill="currentColor">
              <rect y="0" width="12" height="1.5" rx="0.75"/>
              <rect x="2" y="4" width="8" height="1.5" rx="0.75"/>
              <rect x="4" y="8" width="4" height="1.5" rx="0.75"/>
            </svg>
            Filter
          </button>
        </div>
      </div>

      {err && <div style={{ padding:"8px 18px", fontFamily:sans, fontSize:12, fontWeight:500, color:"#E05555", background:"#2A1A1A", borderBottom:"1px solid #333" }}>Error: {err}</div>}

      {/* ── Gantt body ── */}
      <div
        ref={scrollRef}
        style={{ flex:1, overflow:"auto", position:"relative" }}
      >
        {/* Content container — wide enough for full timeline */}
        <div style={{ minWidth: LEFT_W + timelineW, position:"relative" }}>

          {/* ── Sticky header row ── */}
          <div style={{ position:"sticky", top:0, zIndex:10, display:"flex", background: "#1A1A1A", borderBottom:"1px solid #333" }}>

            {/* Frozen corner */}
            <div style={{ width: LEFT_W, flexShrink:0, display:"flex", alignItems:"center",
              padding:"0 16px", borderRight:"1px solid #333", height: HDR_H1+HDR_H2 }}>
              <span style={{ fontFamily:sans, fontSize:11, fontWeight:600, color:"#888" }}>
                {filtered.length} {filtered.length === 1 ? 'Project' : 'Projects'}
              </span>
            </div>

            {/* Timeline header */}
            <div style={{ flex:1, position:"relative", height: HDR_H1+HDR_H2, overflow:"hidden" }}>
              {/* Month labels */}
              {monthGroups.map(mg=>(
                <div key={mg.key} style={{ position:"absolute", left: mg.start * dayW, top:0,
                  width: mg.count * dayW, height: HDR_H1,
                  display:"flex", alignItems:"center", paddingLeft: 6,
                  borderRight:"1px solid #333", boxSizing:"border-box", overflow:"hidden" }}>
                  <span style={{ fontFamily:sans, fontSize:11, fontWeight:700,
                    color:"#999", whiteSpace:"nowrap", textTransform:"uppercase", letterSpacing:1 }}>{mg.label}</span>
                </div>
              ))}
              {/* Day labels */}
              {dayHeaders.map((d, i) => {
                const isToday = d.toISOString().slice(0,10) === today.toISOString().slice(0,10);
                const isSun = d.getDay() === 0;
                const isMon = d.getDay() === 1;
                const showLabel = dayW >= 11 || d.getDate() === 1 || isToday;
                const DAY_NAMES = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];
                const showDayName = dayW >= 50;
                return (
                  <div key={i} style={{ position:"absolute", left: i * dayW, top: HDR_H1,
                    width: dayW, height: HDR_H2,
                    background: isToday ? C.accent+"22" : isSun||isMon ? C.darkBorder+"44" : "transparent",
                    borderRight: `1px solid ${C.darkBorder}22`,
                    display:"flex", alignItems:"center", justifyContent:"center", gap: 4, boxSizing:"border-box" }}>
                    {showLabel && (
                      <span style={{ fontFamily:mono, fontSize: dayW >= 20 ? 10 : 8,
                        color: isToday ? C.accent : C.darkMuted,
                        fontWeight: isToday ? 700 : 400 }}>
                        {showDayName ? DAY_NAMES[d.getDay()] + " " + d.getDate() : d.getDate()}
                      </span>
                    )}
                  </div>
                );
              })}
              {/* Today diamond marker in header */}
              {todayX >= 0 && todayX <= timelineW && (
                <svg style={{ position:"absolute", left: todayX - 5, top: HDR_H1 + HDR_H2 - 6,
                  pointerEvents:"none", zIndex:5, overflow:"visible" }} width="10" height="10">
                  <polygon points="5,0 10,5 5,10 0,5" fill={C.accent}/>
                </svg>
              )}
            </div>
          </div>

          {/* ── Project rows ── */}
          {filtered.map((proj, ri) => {
            const isHov = hovRow === ri;
            const isSel = bulkSel.has(proj.pageId);
            const riskColor = proj.isOverdue ? "#C0392B" : proj.isAtRisk ? "#E67E22" : null;
            return (
              <div key={proj.pageId} style={{ display:"flex", borderBottom:"1px solid #2A2A2A",
                background: isSel ? C.accent+"10" : isHov ? "#2A2A2A" : "#222222",
                transition:"background 0.1s", minHeight: ROW_H }}
                onMouseEnter={()=>setHovRow(ri)} onMouseLeave={()=>setHovRow(null)}>

                {/* ── Frozen left cell — dark rounded card ── */}
                <div style={{ width: LEFT_W, flexShrink:0, position:"sticky", left:0, zIndex:2,
                  background: "#222222",
                  borderRight:"1px solid #2A2A2A", display:"flex", alignItems:"center", padding:"0 10px", gap:8,
                  transition:"background 0.1s" }}>

                  {/* Bulk select checkbox */}
                  <div onClick={()=>setBulkSel(s=>{const n=new Set(s);n.has(proj.pageId)?n.delete(proj.pageId):n.add(proj.pageId);return n;})}
                    style={{ width:14, height:14, border:`1.5px solid ${isSel ? C.accent : "#444"}`,
                      borderRadius:3, background: isSel ? C.accent : "transparent", flexShrink:0,
                      display:"flex", alignItems:"center", justifyContent:"center", cursor:"pointer",
                      transition:"all 0.1s" }}>
                    {isSel && <span style={{ color:"#fff", fontSize:9, lineHeight:1 }}>✓</span>}
                  </div>

                  {/* Dark card title block */}
                  <div onClick={()=>openDetail(proj)}
                    style={{ flex:1, minWidth:0, background:"#2D2D2D", borderRadius:8,
                      padding:"8px 12px", cursor:"pointer",
                      border: isHov ? "1px solid #444" : "1px solid #363636",
                      transition:"border-color 0.15s" }}>
                    <div style={{ display:"flex", alignItems:"center", gap:5 }}>
                      {riskColor && (
                        <div style={{ width:6, height:6, borderRadius:"50%", background: riskColor,
                          flexShrink:0 }} title={proj.isOverdue ? "Overdue" : "At risk (≤7 days)"} />
                      )}
                      <span style={{ fontFamily:sans, fontSize:12, fontWeight:600,
                        color: riskColor || "#E8E8E8", overflow:"hidden", textOverflow:"ellipsis",
                        whiteSpace:"nowrap" }}>
                        {proj.name}
                      </span>
                    </div>
                    {(proj.status || proj.vendor) && (
                      <div style={{ display:"flex", alignItems:"center", gap:5, marginTop:3, overflow:"hidden" }}>
                        {proj.status && (
                          <span style={{ fontFamily:sans, fontSize:9, fontWeight:500,
                            color: STATUS_COLORS[proj.status]||"#888",
                            whiteSpace:"nowrap" }}>
                            {proj.status}
                          </span>
                        )}
                        {proj.vendor && (
                          <span style={{ fontFamily:sans, fontSize:9, color:"#777",
                            overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>
                            {proj.vendor}
                          </span>
                        )}
                      </div>
                    )}
                  </div>
                </div>

                {/* ── Timeline cell ── */}
                <div style={{ flex:1, position:"relative", overflow:"hidden", height: ROW_H }}>

                  {/* Weekend shading */}
                  {dayW >= 8 && dayHeaders.map((d, i) => (
                    (d.getDay() === 0 || d.getDay() === 6) &&
                    <div key={i} style={{ position:"absolute", left: i*dayW, top:0, width: dayW, height:"100%",
                      background: "rgba(255,255,255,0.02)", pointerEvents:"none" }}/>
                  ))}

                  {/* Vertical grid lines — light grey on dark */}
                  {dayHeaders.map((d, i) => (
                    <div key={i} style={{ position:"absolute", left: i*dayW, top:0, width:1, height:"100%",
                      background: "#333", pointerEvents:"none" }}/>
                  ))}

                  {/* Today line — wasabi green */}
                  {todayX >= 0 && todayX <= timelineW && (
                    <div style={{ position:"absolute", left: todayX, top:0, width:2, height:"100%",
                      background: C.accent, zIndex:2, pointerEvents:"none" }}/>
                  )}

                  {/* Phase bars */}
                  <PhaseBars proj={proj} projIdx={ri} />

                  {/* ── Date markers: target circle / actual circle / delivered outline ── */}
                  {[
                    proj.targetDate    && { date: proj.targetDate,    type: "T" },
                    proj.actualInHands && { date: proj.actualInHands, type: "A" },
                    proj.delivered     && { date: proj.delivered,     type: "D" },
                  ].filter(Boolean).map(({ date, type }) => {
                    const tx = dateToX(date) + dayW/2;
                    if (tx < -34 || tx > timelineW + 34) return null;
                    const cy2 = ROW_H / 2;
                    const MR = 17 * (view === "6mo" ? 0.75 : view === "90d" ? 0.90 : 1);  // shrink for zoomed-out views
                    if (type === "T") return (
                      <div key={`T-${date}`} style={{ position:"absolute",
                        left: tx - MR, top: cy2 - MR,
                        width: MR * 2, height: MR * 2,
                        borderRadius: "50%", background: MARKER.targetInHands,
                        pointerEvents:"none", zIndex:4,
                        boxShadow:"0 2px 6px rgba(0,0,0,0.35)" }}/>
                    );
                    const S = 8;
                    if (type === "A") return (
                      <svg key={`A-${date}`} style={{ position:"absolute", left:tx-S-1, top:cy2-S-1,
                        pointerEvents:"none", zIndex:4, overflow:"visible" }}
                        width={S*2+2} height={S*2+2}>
                        <circle cx={S+1} cy={S+1} r={S} fill={MARKER.actualInHands}/>
                      </svg>
                    );
                    return (
                      <svg key={`D-${date}`} style={{ position:"absolute", left:tx-S-1, top:cy2-S-1,
                        pointerEvents:"none", zIndex:4, overflow:"visible" }}
                        width={S*2+2} height={S*2+2}>
                        <polygon points={`${S+1},1 ${S*2+1},${S+1} ${S+1},${S*2+1} 1,${S+1}`}
                          fill={MARKER.delivered+"44"} stroke={MARKER.delivered} strokeWidth="2"/>
                      </svg>
                    );
                  })}
                </div>
              </div>
            );
          })}

          {/* ── GCal rows ── */}
          {gcalEnabled && gcalEvs.length > 0 && (
            <>
              <div style={{ height: 32, display:"flex", alignItems:"center",
                background:"#1A1A1A", borderBottom:"1px solid #333", position:"sticky", left:0 }}>
                <div style={{ width: LEFT_W, flexShrink:0, padding:"0 16px", borderRight:"1px solid #333" }}>
                  <span style={{ fontFamily:sans, fontSize:11, fontWeight:600, color:"#888" }}>Google Calendar</span>
                </div>
              </div>
              {(() => {
                const cals = [...new Map(gcalEvs.map(e=>[e.calName,e.color])).entries()];
                return cals.map(([calName, calColor]) => {
                  const calEvs = gcalEvs.filter(e => e.calName === calName);
                  const GCAL_ROW_H = 32;
                  return (
                    <div key={calName} style={{ display:"flex", borderBottom:"1px solid #2A2A2A",
                      background:"#222222", minHeight: GCAL_ROW_H }}>
                      <div style={{ width: LEFT_W, flexShrink:0, position:"sticky", left:0, zIndex:2,
                        background:"#222222", borderRight:"1px solid #2A2A2A",
                        display:"flex", alignItems:"center", padding:"0 16px", gap:6 }}>
                        <div style={{ width:8, height:8, borderRadius:"50%", background: calColor, flexShrink:0 }}/>
                        <span style={{ fontFamily:sans, fontSize:11, fontWeight:500, color:"#AAA", overflow:"hidden",
                          textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{calName || "Calendar"}</span>
                      </div>
                      <div style={{ flex:1, position:"relative", height: GCAL_ROW_H }}>
                        {calEvs.map((ev, ei) => {
                          const gx1 = dateToX(ev.startRaw);
                          const gx2 = dateToX(ev.endRaw) + dayW;
                          const gw  = Math.max(dayW, gx2 - gx1);
                          if (gx1 + gw < 0 || gx1 > timelineW) return null;
                          return (
                            <div key={ei}
                              onMouseEnter={()=>setTooltip({ text: ev.name, sub: ev.startRaw === ev.endRaw ? ev.startRaw : `${ev.startRaw} → ${ev.endRaw}`, barColor: calColor })}
                              onMouseLeave={()=>setTooltip(null)}
                              style={{ position:"absolute", left: gx1+1, top:5,
                                width: Math.max(1, gw-2), height: GCAL_ROW_H-10,
                                background: calColor+"44", border:`1px solid ${calColor}`,
                                borderRadius:3, display:"flex", alignItems:"center",
                                overflow:"hidden", cursor:"default", boxSizing:"border-box" }}>
                              {gw > 30 && (
                                <span style={{ fontFamily:sans, fontSize:10, fontWeight:500, color: calColor, paddingLeft:6,
                                  whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>
                                  {ev.name}
                                </span>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  );
                });
              })()}
            </>
          )}

          {loading && projects.length === 0 && (
            <div style={{ textAlign:"center", padding:"80px 0", fontFamily:sans, fontSize:14,
              fontWeight:500, color:"#777" }}>
              <div style={{ width:16, height:16, borderRadius:"50%", border:"2px solid #444", borderTopColor:C.accent, animation:"spin 0.8s linear infinite", margin:"0 auto 12px" }}></div>
              <div>Loading projects…</div>
            </div>
          )}
          {!loading && filtered.length === 0 && projects.length > 0 && (
            <div style={{ textAlign:"center", padding:"60px 0", fontFamily:sans, fontSize:14,
              fontWeight:500, color:"#777" }}>No projects match current filters.</div>
          )}

          {/* Today marker at top of timeline — wasabi green */}
          {todayX >= 0 && todayX <= timelineW && (
            <div style={{ position:"absolute", left: LEFT_W + todayX, top: HDR_H1+HDR_H2,
              width:2, background: C.accent, pointerEvents:"none",
              bottom:0, zIndex:1 }}/>
          )}
        </div>
      </div>

      {/* ── Tooltip ── */}
      {tooltip && (
        <div style={{ position:"fixed", bottom:24, left:"50%", transform:"translateX(-50%)",
          background: C.dark, color: C.darkText, padding:"10px 18px", borderRadius:10,
          fontFamily:sans, fontSize:12, fontWeight:500, lineHeight:1.5,
          pointerEvents:"none", zIndex:9999, boxShadow:"0 4px 20px rgba(0,0,0,0.3)",
          display:"flex", alignItems:"center", gap:12, border:`1px solid ${C.darkBorder}` }}>
          <div style={{ width:16, height:4, background: tooltip.barColor, borderRadius:999, flexShrink:0 }}/>
          <span style={{ fontWeight:600 }}>{tooltip.text}</span>
          <span style={{ color: C.darkMuted, fontFamily:mono, fontSize:10 }}>{tooltip.sub}</span>
        </div>
      )}

      {/* ── Detail / Edit panel ── */}
      {detailProj && (
        <div onClick={()=>setDetailProj(null)} style={{ position:"fixed", inset:0, zIndex:1200,
          background:"rgba(0,0,0,0.4)", animation:"drawerFade 0.18s ease" }}>
          <div onClick={e=>e.stopPropagation()} style={{
            position:"absolute", top:0, right:0, bottom:0, width:340,
            background:"#1E1E1E", borderLeft:"1px solid #333",
            display:"flex", flexDirection:"column", borderRadius:"12px 0 0 12px",
            animation:"drawerSlide 0.22s cubic-bezier(0.16,1,0.3,1)",
          }}>
            {/* Header */}
            <div style={{ padding:"20px 24px 18px", borderBottom:"1px solid #333",
              background:"#1A1A1A", borderTopLeftRadius:12,
              display:"flex", alignItems:"flex-start", justifyContent:"space-between", flexShrink:0 }}>
              <div>
                <div style={{ fontFamily:sans, fontSize:15, fontWeight:700, color:"#E8E8E8", marginBottom:6 }}>{detailProj.name}</div>
                {detailProj.status && (
                  <span style={{ fontFamily:sans, fontSize:11, fontWeight:500,
                    background:(STATUS_COLORS[detailProj.status]||"#888")+"22",
                    color: STATUS_COLORS[detailProj.status]||"#888", padding:"3px 10px", borderRadius:999 }}>
                    {detailProj.status}
                  </span>
                )}
              </div>
              <button onClick={()=>setDetailProj(null)} style={{ background:"none", border:"none",
                cursor:"pointer", outline:"none", fontSize:18, color:"#666", padding:4, lineHeight:1, borderRadius:6 }}>✕</button>
            </div>

            {/* Scrollable fields */}
            <div style={{ flex:1, overflowY:"auto", padding:"20px 24px" }}>
              {/* Status */}
              <div style={{ marginBottom:18 }}>
                <div style={{ fontFamily:sans, fontSize:11, fontWeight:600, letterSpacing:"0.04em",
                  textTransform:"uppercase", color:"#888", marginBottom:8 }}>Status</div>
                <select value={editFields._status||""} onChange={e=>setEditFields(f=>({...f,_status:e.target.value}))}
                  style={{ width:"100%", fontFamily:sans, fontSize:13, padding:"9px 12px",
                    background:"#2A2A2A", border:"1px solid #333", color:"#E8E8E8",
                    borderRadius:8, cursor:"pointer", outline:"none" }}>
                  {Object.keys(STATUS_COLORS).map(s=>(
                    <option key={s} value={s}>{s}</option>
                  ))}
                </select>
              </div>

              {/* Date fields */}
              {Object.entries(editFields).filter(([k])=>!k.startsWith("_")).map(([fieldName, val]) => {
                const fl = fieldName.toLowerCase();
                const isRange = fl.includes("production") || fl.includes("ship") || fl.includes("design") || fl.includes("creative");
                return (
                  <div key={fieldName} style={{ marginBottom:16 }}>
                    <div style={{ fontFamily:sans, fontSize:11, fontWeight:600, letterSpacing:"0.04em",
                      textTransform:"uppercase", color:"#888", marginBottom:8 }}>{fieldName}</div>
                    <div style={{ display:"flex", gap:8, alignItems:"center" }}>
                      <input type="date" value={val.start||""} onChange={e=>setEditFields(f=>({...f,[fieldName]:{...f[fieldName],start:e.target.value}}))}
                        style={{ flex:1, fontFamily:mono, fontSize:11, padding:"8px 10px",
                          background:"#2A2A2A", border:"1px solid #333", color:"#E8E8E8",
                          outline:"none", borderRadius:8 }}/>
                      {(isRange || val.end) && (
                        <>
                          <span style={{ fontFamily:sans, fontSize:14, color:"#888", lineHeight:1 }}>→</span>
                          <input type="date" value={val.end||""} onChange={e=>setEditFields(f=>({...f,[fieldName]:{...f[fieldName],end:e.target.value}}))}
                            style={{ flex:1, fontFamily:mono, fontSize:10, padding:"6px 8px",
                              background:"#2A2A2A", border:"1px solid #333", color:"#E8E8E8", outline:"none" }}/>
                        </>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Save */}
            <div style={{ padding:"16px 24px", borderTop:"1px solid #333", flexShrink:0 }}>
              {saveMsg && <div style={{ fontFamily:sans, fontSize:12, fontWeight:500,
                color: saveMsg.startsWith("Error") ? "#B84040" : C.accent,
                marginBottom:12 }}>{saveMsg}</div>}
              <div style={{ display:"flex", gap:8 }}>
                <button onClick={saveDetail} disabled={saving} style={{
                  flex:1, background: C.accent, border:"none", padding:"11px",
                  fontFamily:sans, fontSize:13, fontWeight:600,
                  color:"#fff", cursor: saving ? "default" : "pointer", opacity: saving ? 0.7 : 1,
                  borderRadius:8 }}>
                  {saving ? "Saving…" : "Save to Notion"}
                </button>
                <button onClick={()=>setDetailProj(null)} style={{
                  background:"none", border:"1px solid #333", padding:"11px 18px",
                  fontFamily:sans, fontSize:13, fontWeight:500, color:"#888",
                  cursor:"pointer", outline:"none", borderRadius:8 }}>
                  Cancel
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ── Filter drawer ── */}
      {filterOpen && (
        <div onClick={()=>setFilterOpen(false)} style={{ position:"fixed", inset:0, zIndex:1100,
          background:"rgba(0,0,0,0.4)", animation:"drawerFade 0.18s ease" }}>
          <div onClick={e=>e.stopPropagation()} style={{
            position:"absolute", top:0, right:0, bottom:0, width:300,
            background:"#1E1E1E", borderLeft:"1px solid #333",
            display:"flex", flexDirection:"column", borderRadius:"12px 0 0 12px",
            animation:"drawerSlide 0.22s cubic-bezier(0.16,1,0.3,1)",
          }}>
            <div style={{ padding:"18px 24px 16px", borderBottom:"1px solid #333",
              background:"#1A1A1A", borderTopLeftRadius:12,
              display:"flex", alignItems:"center", justifyContent:"space-between", flexShrink:0 }}>
              <span style={{ fontFamily:sans, fontSize:14, fontWeight:700, color:"#E8E8E8" }}>Filters</span>
              <button onClick={()=>setFilterOpen(false)} style={{ background:"none", border:"none",
                cursor:"pointer", outline:"none", fontSize:18, color:"#666", lineHeight:1, borderRadius:6 }}>✕</button>
            </div>

            <div style={{ flex:1, overflowY:"auto", padding:"20px 24px 32px" }}>

              {/* Status */}
              <div style={{ marginBottom:24 }}>
                <div style={{ fontFamily:sans, fontSize:11, fontWeight:700, letterSpacing:"0.06em",
                  textTransform:"uppercase", color:"#888", marginBottom:12 }}>Status</div>
                <div style={{ display:"flex", flexWrap:"wrap", gap:6 }}>
                  {allStatuses.map(s=>{
                    const on = statusFilt.includes(s);
                    return (
                      <button key={s} onClick={()=>setStatusFilt(f=>on?f.filter(x=>x!==s):[...f,s])} style={{
                        background: on ? (STATUS_COLORS[s]||C.accent)+"18" : "transparent",
                        border:`1px solid ${on ? STATUS_COLORS[s]||C.accent : "#333"}`,
                        padding:"5px 12px", fontFamily:sans, fontSize:12, fontWeight: on ? 600 : 400,
                        color: on ? STATUS_COLORS[s]||C.accent : "#AAA",
                        cursor:"pointer", outline:"none", borderRadius:999, transition:"all 0.1s" }}>{s}</button>
                    );
                  })}
                </div>
              </div>

              {/* Vendor */}
              {allVendors.length > 0 && (
                <div style={{ marginBottom:24 }}>
                  <div style={{ fontFamily:sans, fontSize:11, fontWeight:700, letterSpacing:"0.06em",
                    textTransform:"uppercase", color:"#888", marginBottom:12 }}>Vendor</div>
                  <div style={{ display:"flex", flexWrap:"wrap", gap:6 }}>
                    {allVendors.map(v=>{
                      const on = vendorFilt.includes(v);
                      return (
                        <button key={v} onClick={()=>setVendorFilt(f=>on?f.filter(x=>x!==v):[...f,v])} style={{
                          background: on ? C.accent+"18" : "transparent",
                          border:`1px solid ${on ? C.accent : "#333"}`,
                          padding:"5px 12px", fontFamily:sans, fontSize:12, fontWeight: on ? 600 : 400,
                          color: on ? C.accent : "#AAA",
                          cursor:"pointer", outline:"none", borderRadius:999, transition:"all 0.1s" }}>{v}</button>
                      );
                    })}
                  </div>
                </div>
              )}

              {/* Bulk reschedule */}
              <div style={{ marginBottom:24 }}>
                <div style={{ fontFamily:sans, fontSize:11, fontWeight:700, letterSpacing:"0.06em",
                  textTransform:"uppercase", color:"#888", marginBottom:12 }}>Bulk Reschedule</div>
                <div style={{ fontFamily:sans, fontSize:12, color:"#AAA", marginBottom:10 }}>
                  {bulkSel.size} project{bulkSel.size !== 1 ? "s" : ""} selected
                </div>
                <div style={{ display:"flex", gap:8, alignItems:"center", marginBottom:10 }}>
                  <span style={{ fontFamily:sans, fontSize:12, color:"#888" }}>Shift by</span>
                  <input type="number" value={bulkDays} onChange={e=>setBulkDays(e.target.value)}
                    style={{ width:70, fontFamily:mono, fontSize:12, padding:"7px 10px",
                      background:"#2A2A2A", border:"1px solid #333",
                      color:"#E8E8E8", outline:"none", borderRadius:8, textAlign:"center" }}/>
                  <span style={{ fontFamily:sans, fontSize:12, color:"#888" }}>days</span>
                </div>
                <button onClick={applyBulk} disabled={bulkSel.size === 0} style={{
                  width:"100%", background: bulkSel.size > 0 ? C.accent : "#333",
                  border:"none", padding:"10px", fontFamily:sans, fontSize:13, fontWeight:600,
                  color: bulkSel.size > 0 ? "#fff" : "#888",
                  cursor: bulkSel.size > 0 ? "pointer" : "default", borderRadius:8, transition:"all 0.15s" }}>
                  Apply to {bulkSel.size} Project{bulkSel.size !== 1 ? "s" : ""}
                </button>
                {bulkSel.size > 0 && (
                  <button onClick={()=>setBulkSel(new Set())} style={{ width:"100%", background:"none",
                    border:"none", padding:"7px", fontFamily:sans, fontSize:12, color:"#888",
                    cursor:"pointer", outline:"none", marginTop:6, borderRadius:6 }}>Clear selection</button>
                )}
              </div>
            </div>

            {/* Reset filters */}
            {(statusFilt.length||vendorFilt.length) > 0 && (
              <div style={{ padding:"14px 24px", borderTop:"1px solid #333", flexShrink:0 }}>
                <button onClick={()=>{setStatusFilt([]);setVendorFilt([]);}} style={{
                  width:"100%", background:"none", border:"1px solid #333",
                  padding:"9px", fontFamily:sans, fontSize:12, fontWeight:500,
                  color:"#888", cursor:"pointer", outline:"none", borderRadius:8 }}>
                  Clear All Filters
                </button>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}


// ─── ARCHIVE PAGE ─────────────────────────────────────────────────────────────
async function fetchArchiveData() {
  const ARCHIVE_START = new Date("2026-01-01T00:00:00");
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  yesterday.setHours(23, 59, 59, 999);

  // Fetch projects + changelog in parallel
  const [allPages, clPages] = await Promise.all([
    queryAll(DB.projects),
    queryAll(DB.changelog),
  ]);

  // ── Project events ────────────────────────────────────────────────────────
  const projectEvents = [];
  for (const page of allPages) {
    const props = page.properties || {};
    let projectName = "Untitled";
    for (const v of Object.values(props)) {
      if (v.type === "title" && v.title?.[0]?.plain_text) { projectName = v.title[0].plain_text; break; }
    }
    const status = props.Status?.select?.name || "";

    for (const [fieldName, prop] of Object.entries(props)) {
      if (prop.type !== "date" || !prop.date?.start) continue;

      const addEvent = (raw, label) => {
        const d = new Date(raw + "T00:00:00");
        if (d >= ARCHIVE_START && d <= yesterday) {
          projectEvents.push({ type: "project", date: d, dateStr: raw, projectName, pageId: page.id, label, fieldName, status });
        }
      };

      addEvent(prop.date.start, prop.date.end ? fieldName + " (Start)" : fieldName);
      if (prop.date.end && prop.date.end !== prop.date.start) addEvent(prop.date.end, fieldName + " (End)");
    }
  }

  // ── Changelog events ──────────────────────────────────────────────────────
  const changelogEvents = [];
  for (const page of clPages) {
    const props = page.properties || {};
    const dateStr = props.Date?.title?.[0]?.plain_text || "";
    if (!dateStr) continue;
    const d = new Date(dateStr + "T00:00:00");
    if (d < ARCHIVE_START || d > yesterday) continue;
    changelogEvents.push({
      type: "changelog",
      date: d,
      dateStr,
      pageId: page.id,
      changes:    props.Changes?.rich_text?.map(r => r.plain_text).join("") || "",
      rulesFired: props["Rules Fired"]?.number || 0,
      errors:     props.Errors?.rich_text?.[0]?.plain_text || "",
    });
  }

  // Sort everything chronologically
  const all = [...projectEvents, ...changelogEvents].sort((a, b) => a.date - b.date);
  return { events: all, startDate: ARCHIVE_START, endDate: yesterday };
}

// ─── VENDOR CRM ───────────────────────────────────────────────────────────────
function VendorCRM({ vendorTab, setVendorTab }) {
  const mono = FONT;
  const sans = "'Outfit','DM Sans',sans-serif";

  const [vendors, setVendors]           = useState(null);
  const [allProjects, setAllProjects]   = useState([]);
  const [loading, setLoading]           = useState(false);
  const [error, setError]               = useState(null);
  const [searchQ, setSearchQ]           = useState('');
  const [statusFilter, setStatusFilter] = useState('All');
  const [editingVendor, setEditingVendor] = useState(null); // null | 'new' | vendor obj
  const [editData, setEditData]         = useState({});
  const [saving, setSaving]             = useState(false);
  const [saveError, setSaveError]       = useState(null);

  const STATUSES = ['All', 'Active', 'On Hold', 'Prospect', 'Dropped'];
  const STATUS_COLOR = {
    'Active':   C.accent,
    'On Hold':  '#F5A623',
    'Prospect': '#5B9CF6',
    'Dropped':  '#E05252',
  };
  const TYPE_COLOR = {
    'Packaging':        C.accent,
    'Displays':         '#5B9CF6',
    'Signage':          '#FF8C42',
    'Labels':           '#E87CA0',
    'Print Materials':  '#A78BFA',
    'Promotional Items':'#FBBF24',
    'Other':            '#9CA3AF',
  };
  const PRODUCT_TYPES = ['Packaging','Displays','Signage','Labels','Print Materials','Promotional Items','Other'];

  const parseVendor = (p) => ({
    id: p.id,
    name:         p.properties['Vendor Name']?.title?.map(t => t.plain_text).join('') || 'Unnamed',
    status:       p.properties.Status?.status?.name || '',
    email:        p.properties.Email?.email || '',
    phone:        p.properties.Phone?.phone_number || '',
    contact:      p.properties['Primary Contact']?.rich_text?.map(t => t.plain_text).join('') || '',
    productTypes: p.properties['Product Types']?.multi_select?.map(o => o.name) || [],
    rating:       p.properties.Rating?.number ?? null,
    notes:        p.properties.Notes?.rich_text?.map(t => t.plain_text).join('') || '',
    paymentTerms: p.properties['Payment Terms']?.rich_text?.map(t => t.plain_text).join('') || '',
    projectIds:   p.properties.Projects?.relation?.map(r => r.id) || [],
  });

  const parseProject = (p) => {
    const props = p.properties || {};
    let targetDate = '', actualInHands = '';
    for (const [k, v] of Object.entries(props)) {
      if (v.type !== 'date' || !v.date?.start) continue;
      const kl = k.toLowerCase();
      if (!targetDate && (kl.includes('target') || kl.includes('in-hands') || kl.includes('in hands'))) targetDate = v.date.start;
      if (!actualInHands && kl.includes('actual') && (kl.includes('hand') || kl.includes('receipt'))) actualInHands = v.date.start;
    }
    let deltaDays = null;
    if (targetDate && actualInHands) {
      const t = new Date(targetDate + 'T00:00:00'), a = new Date(actualInHands + 'T00:00:00');
      deltaDays = Math.round((a - t) / 86400000);
    }
    return {
      id:           p.id,
      name:         props['Project Name']?.title?.map(t => t.plain_text).join('') || 'Unnamed',
      status:       props.Status?.select?.name || '',
      vendorIds:    props.Vendor?.relation?.map(r => r.id) || [],
      targetDate,
      actualInHands,
      deltaDays,
    };
  };

  const load = async () => {
    setLoading(true); setError(null);
    try {
      const [vRaw, pRaw] = await Promise.all([
        queryAll(DB.vendors),
        queryAll(DB.projects),
      ]);
      setVendors(vRaw.map(parseVendor));
      setAllProjects(pRaw.map(parseProject));
    } catch (e) { setError(e.message); }
    setLoading(false);
  };

  useEffect(() => { load(); }, []);

  // Watch for new-vendor subnav click
  useEffect(() => {
    if (vendorTab === 'new-vendor') {
      openNew();
      setVendorTab('cards');
    }
  }, [vendorTab]);

  // Build vendor → active projects map
  const projectsByVendor = useMemo(() => {
    const map = {};
    allProjects.forEach(proj => {
      proj.vendorIds.forEach(vid => {
        if (!map[vid]) map[vid] = [];
        const statusDone = ['Delivered','Warehoused','Cancelled'].includes(proj.status);
        if (!statusDone) map[vid].push(proj);
      });
    });
    return map;
  }, [allProjects]);

  // Per-vendor performance: avg delta from delivered projects that have both dates
  const vendorPerf = useMemo(() => {
    const map = {};
    allProjects.forEach(proj => {
      if (proj.deltaDays == null) return;
      if (!['Delivered','Warehoused'].includes(proj.status)) return;
      proj.vendorIds.forEach(vid => {
        if (!map[vid]) map[vid] = [];
        map[vid].push(proj.deltaDays);
      });
    });
    const result = {};
    for (const [vid, deltas] of Object.entries(map)) {
      const avg = deltas.reduce((s, d) => s + d, 0) / deltas.length;
      result[vid] = { avg: Math.round(avg * 10) / 10, count: deltas.length };
    }
    return result;
  }, [allProjects]);

  const filtered = useMemo(() => {
    if (!vendors) return [];
    return vendors.filter(v => {
      const matchStatus = statusFilter === 'All' || v.status === statusFilter;
      const q = searchQ.toLowerCase();
      const matchSearch = !q || v.name.toLowerCase().includes(q)
        || v.email.toLowerCase().includes(q)
        || v.contact.toLowerCase().includes(q)
        || v.productTypes.some(t => t.toLowerCase().includes(q));
      return matchStatus && matchSearch;
    }).sort((a, b) => {
      // Active first, then On Hold, Prospect, Dropped, empty
      const order = { 'Active': 0, 'On Hold': 1, 'Prospect': 2, 'Dropped': 3, '': 4 };
      return (order[a.status] ?? 4) - (order[b.status] ?? 4);
    });
  }, [vendors, statusFilter, searchQ]);

  const openNew = () => {
    setEditData({ name:'', status:'Prospect', email:'', phone:'', contact:'', productTypes:[], rating:'', notes:'', paymentTerms:'' });
    setEditingVendor('new');
    setSaveError(null);
  };

  const openEdit = (v) => {
    setEditData({ ...v, rating: v.rating != null ? String(v.rating) : '' });
    setEditingVendor(v);
    setSaveError(null);
  };

  const saveVendor = async () => {
    if (!editData.name.trim()) { setSaveError('Vendor name is required'); return; }
    setSaving(true); setSaveError(null);
    const rating = editData.rating !== '' ? parseFloat(editData.rating) : null;
    const props = {
      'Vendor Name':     { title: [{ text: { content: editData.name.trim() } }] },
      'Status':          { status: { name: editData.status || 'Prospect' } },
      'Email':           { email: editData.email || null },
      'Phone':           { phone_number: editData.phone || null },
      'Primary Contact': { rich_text: [{ text: { content: editData.contact } }] },
      'Product Types':   { multi_select: editData.productTypes.map(n => ({ name: n })) },
      'Rating':          { number: isNaN(rating) ? null : rating },
      'Notes':           { rich_text: [{ text: { content: editData.notes } }] },
      'Payment Terms':   { rich_text: [{ text: { content: editData.paymentTerms } }] },
    };
    try {
      if (editingVendor === 'new') {
        const res = await fetch(`${WORKER_URL}/page`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ parent: { database_id: DB.vendors }, properties: props }),
        });
        const data = await res.json();
        if (data.error) throw new Error(JSON.stringify(data.error));
      } else {
        const res = await fetch(`${WORKER_URL}/page/${editingVendor.id}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ properties: props }),
        });
        const data = await res.json();
        if (data.error) throw new Error(JSON.stringify(data.error));
      }
      setEditingVendor(null);
      await load();
    } catch (e) { setSaveError(e.message); }
    setSaving(false);
  };

  // ── Shared input style ──────────────────────────────────────────────────────
  const inputSt = {
    width: '100%', boxSizing: 'border-box',
    background: '#2A2A2A', border: '1px solid #333',
    borderRadius: 8, padding: '8px 12px',
    fontFamily: sans, fontSize: 13, color: '#E8E8E8',
    outline: 'none',
  };

  // ── Rating bar ──────────────────────────────────────────────────────────────
  const RatingBar = ({ value }) => {
    if (value == null) return <span style={{ fontFamily: sans, fontSize: 11, color: '#888' }}>No rating</span>;
    const pct = Math.min(100, Math.max(0, (value / 10) * 100));
    const col = value >= 7 ? '#7DC143' : value >= 4 ? '#F5A623' : '#E05252';
    return (
      <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
        <div style={{ flex: 1, height: 4, background: '#363636', borderRadius: 2, overflow: 'hidden' }}>
          <div style={{ width: `${pct}%`, height: '100%', background: col, borderRadius: 2, transition: 'width 0.3s' }}/>
        </div>
        <span style={{ fontFamily: mono, fontSize: 11, color: col, flexShrink: 0 }}>{value.toFixed(1)}</span>
      </div>
    );
  };

  // ── Status pill ─────────────────────────────────────────────────────────────
  const StatusPill = ({ status }) => (
    <span style={{
      fontFamily: sans, fontSize: 10, fontWeight: 600,
      letterSpacing: '0.08em', textTransform: 'uppercase',
      color: STATUS_COLOR[status] || '#888',
      background: `${STATUS_COLOR[status] || '#888'}18`,
      border: `1px solid ${STATUS_COLOR[status] || '#333'}40`,
      borderRadius: 999, padding: '2px 8px',
    }}>{status || 'Unknown'}</span>
  );

  // ── Project chip ────────────────────────────────────────────────────────────
  const ProjectChip = ({ proj }) => {
    const col = STATUS_COLORS[proj.status] || '#888';
    return (
      <div style={{
        display: 'flex', alignItems: 'center', gap: 5,
        background: '#252525', border: '1px solid #363636',
        borderRadius: 6, padding: '3px 8px',
        fontFamily: sans, fontSize: 11,
      }}>
        <div style={{ width: 6, height: 6, borderRadius: '50%', background: col, flexShrink: 0 }}/>
        <span style={{ color: '#E8E8E8' }}>{proj.name}</span>
        <span style={{ color: col, fontWeight: 500 }}>{proj.status}</span>
      </div>
    );
  };

  return (
    <div style={{ flex: 1, display: 'flex', flexDirection: 'column', minHeight: 0, background: '#1E1E1E', overflow: 'hidden' }}>

      {/* ── Toolbar ── */}
      <div style={{
        display: 'flex', alignItems: 'center', gap: 10, flexShrink: 0,
        padding: '12px 20px', borderBottom: '1px solid #2A2A2A',
        background: '#1E1E1E',
      }}>
        {/* Search */}
        <div style={{ position: 'relative', flex: 1, maxWidth: 280 }}>
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"
            strokeLinecap="round" style={{ position: 'absolute', left: 10, top: '50%', transform: 'translateY(-50%)', color: '#888', pointerEvents: 'none' }}>
            <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
          </svg>
          <input
            value={searchQ} onChange={e => setSearchQ(e.target.value)}
            placeholder="Search vendors…"
            style={{ ...inputSt, padding: '7px 12px 7px 32px', borderRadius: 999 }}
          />
        </div>

        {/* Status filter pills */}
        <div style={{ display: 'flex', gap: 4 }}>
          {STATUSES.map(s => (
            <button key={s} onClick={() => setStatusFilter(s)} style={{
              background: statusFilter === s ? `${STATUS_COLOR[s] || C.accent}18` : 'none',
              border: `1px solid ${statusFilter === s ? (STATUS_COLOR[s] || C.accent) : '#333'}`,
              borderRadius: 999, padding: '4px 12px',
              fontFamily: sans, fontSize: 11, fontWeight: statusFilter === s ? 600 : 400,
              color: statusFilter === s ? (STATUS_COLOR[s] || C.accent) : '#888',
              cursor: 'pointer', outline: 'none', transition: 'all 0.1s',
            }}>{s}</button>
          ))}
        </div>

        <div style={{ flex: 1 }}/>

        {/* Refresh */}
        <button onClick={load} disabled={loading} style={{
          background: 'none', border: '1px solid #333',
          borderRadius: 999, padding: '6px 10px',
          color: '#888', cursor: loading ? 'default' : 'pointer',
          display: 'flex', alignItems: 'center', opacity: loading ? 0.5 : 1,
        }}
          onMouseEnter={e => { if (!loading) e.currentTarget.style.borderColor = C.accent; }}
          onMouseLeave={e => { e.currentTarget.style.borderColor = '#333'; }}>
          <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
            <polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/>
          </svg>
        </button>

        {/* New Vendor */}
        <button onClick={openNew} style={{
          background: C.accent, border: 'none', borderRadius: 999,
          padding: '7px 18px', fontFamily: sans, fontSize: 12, fontWeight: 600,
          color: '#fff', cursor: 'pointer', outline: 'none',
          display: 'flex', alignItems: 'center', gap: 7,
        }}>
          <svg width="12" height="12" viewBox="0 0 12 12" fill="none">
            <line x1="6" y1="1" x2="6" y2="11" stroke="white" strokeWidth="2" strokeLinecap="round"/>
            <line x1="1" y1="6" x2="11" y2="6" stroke="white" strokeWidth="2" strokeLinecap="round"/>
          </svg>
          New Vendor
        </button>
      </div>

      {/* ── Count bar ── */}
      <div style={{ padding: '8px 20px', borderBottom: '1px solid #2A2A2A', background: '#1E1E1E', flexShrink: 0 }}>
        <span style={{ fontFamily: sans, fontSize: 11, color: '#888', letterSpacing: '0.06em', textTransform: 'uppercase' }}>
          {loading ? 'Loading…' : error ? `Error: ${error}` : `${filtered.length} vendor${filtered.length !== 1 ? 's' : ''}`}
        </span>
      </div>

      {/* ── Card grid ── */}
      <div style={{ flex: 1, overflowY: 'auto', padding: '20px' }}>
        {!loading && !error && filtered.length === 0 && (
          <div style={{ textAlign: 'center', color: '#888', fontFamily: sans, fontSize: 13, marginTop: 60 }}>
            No vendors found
          </div>
        )}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(300px, 1fr))', gap: 16 }}>
          {filtered.map(vendor => {
            const projects = projectsByVendor[vendor.id] || [];
            return (
              <div key={vendor.id} style={{
                background: '#2D2D2D', border: '1px solid #363636',
                borderRadius: 8, display: 'flex', flexDirection: 'column',
                overflow: 'hidden', transition: 'border-color 0.15s',
              }}
                onMouseEnter={e => e.currentTarget.style.borderColor = '#555'}
                onMouseLeave={e => e.currentTarget.style.borderColor = '#363636'}
              >
                {/* Card header — gantt-bar pill */}
                <div style={{ padding: '10px 14px 10px' }}>
                  <div style={{
                    display: 'flex', alignItems: 'center', gap: 10,
                    background: STATUS_COLOR[vendor.status] || '#555',
                    borderRadius: 17, height: 34, padding: '0 14px',
                    boxShadow: '0 2px 4px rgba(0,0,0,0.3)',
                  }}>
                    <span style={{ fontFamily: sans, fontSize: 13, fontWeight: 700, color: '#fff', flex: 1, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {vendor.name}
                    </span>
                    <span style={{ fontFamily: sans, fontSize: 10, fontWeight: 600, color: 'rgba(255,255,255,0.85)', letterSpacing: '0.06em', textTransform: 'uppercase', flexShrink: 0 }}>
                      {vendor.status || 'Unknown'}
                    </span>
                  </div>
                  {/* Product type tags */}
                  {vendor.productTypes.length > 0 && (
                    <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4, marginTop: 8 }}>
                      {vendor.productTypes.map(t => (
                        <span key={t} style={{
                          fontFamily: sans, fontSize: 10, fontWeight: 500,
                          color: TYPE_COLOR[t] || '#888',
                          background: `${TYPE_COLOR[t] || '#888'}18`,
                          borderRadius: 4, padding: '2px 6px',
                        }}>{t}</span>
                      ))}
                    </div>
                  )}
                </div>

                {/* Card body */}
                <div style={{ padding: '8px 16px 12px', display: 'flex', flexDirection: 'column', gap: 7, flex: 1 }}>
                  {/* Rating + Delivery performance */}
                  <RatingBar value={vendor.rating}/>
                  {(() => {
                    const perf = vendorPerf[vendor.id];
                    if (!perf) return null;
                    const late  = perf.avg > 0;
                    const early = perf.avg < 0;
                    const col   = late ? '#E05252' : early ? '#7DC143' : '#9CA3AF';
                    const label = perf.avg === 0 ? 'On time avg'
                      : late  ? `+${perf.avg}d avg late`
                      : `${perf.avg}d avg early`;
                    return (
                      <div style={{ display:'flex', alignItems:'center', gap:6, marginTop:2 }}>
                        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke={col} strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
                          <rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>
                        </svg>
                        <span style={{ fontFamily: sans, fontSize:11, fontWeight:600, color:col }}>{label}</span>
                        <span style={{ fontFamily: sans, fontSize:10, color:'#888', marginLeft:'auto' }}>
                          {perf.count} project{perf.count!==1?'s':''}
                        </span>
                      </div>
                    );
                  })()}

                  {/* Contact rows */}
                  {[
                    { icon: 'M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z M22 6l-10 7L2 6', val: vendor.email, href: `mailto:${vendor.email}` },
                    { icon: 'M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z', val: vendor.phone },
                    { icon: 'M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2 M12 3a4 4 0 1 0 0 8 4 4 0 0 0 0-8z', val: vendor.contact },
                    { icon: 'M21 4H3a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h18a2 2 0 0 0 2-2V6a2 2 0 0 0-2-2z M1 10h22', val: vendor.paymentTerms },
                  ].filter(r => r.val).map((row, i) => (
                    <div key={i} style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                      <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="#888" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" style={{ flexShrink: 0 }}>
                        <path d={row.icon}/>
                      </svg>
                      {row.href
                        ? <a href={row.href} style={{ fontFamily: sans, fontSize: 12, color: C.accent, textDecoration: 'none' }}>{row.val}</a>
                        : <span style={{ fontFamily: sans, fontSize: 12, color: '#E8E8E8' }}>{row.val}</span>
                      }
                    </div>
                  ))}

                  {/* Active projects */}
                  {projects.length > 0 && (
                    <div style={{ marginTop: 4 }}>
                      <div style={{ fontFamily: sans, fontSize: 10, fontWeight: 600, color: '#888', letterSpacing: '0.08em', textTransform: 'uppercase', marginBottom: 6 }}>
                        Active Projects ({projects.length})
                      </div>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                        {projects.slice(0, 3).map(p => <ProjectChip key={p.id} proj={p}/>)}
                        {projects.length > 3 && (
                          <span style={{ fontFamily: sans, fontSize: 11, color: '#888', paddingLeft: 4 }}>
                            +{projects.length - 3} more
                          </span>
                        )}
                      </div>
                    </div>
                  )}

                  {/* Notes preview */}
                  {vendor.notes && (
                    <div style={{
                      marginTop: 4, padding: '7px 10px',
                      background: '#252525', borderRadius: 6,
                      fontFamily: sans, fontSize: 11, color: '#AAA',
                      lineHeight: 1.5,
                      display: '-webkit-box', WebkitLineClamp: 2, WebkitBoxOrient: 'vertical', overflow: 'hidden',
                    }}>
                      {vendor.notes}
                    </div>
                  )}
                </div>

                {/* Card footer */}
                <div style={{ padding: '10px 16px', borderTop: '1px solid #363636' }}>
                  <button onClick={() => openEdit(vendor)} style={{
                    background: 'none', border: '1px solid #363636',
                    borderRadius: 999, padding: '5px 16px',
                    fontFamily: sans, fontSize: 12, color: '#AAA',
                    cursor: 'pointer', outline: 'none', display: 'flex', alignItems: 'center', gap: 6,
                    transition: 'all 0.1s',
                  }}
                    onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
                    onMouseLeave={e => { e.currentTarget.style.borderColor = '#363636'; e.currentTarget.style.color = '#AAA'; }}
                  >
                    <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                      <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                      <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                    </svg>
                    Edit
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      </div>

      {/* ── Edit / New Vendor Drawer ── */}
      {editingVendor !== null && (
        <div style={{ position: 'fixed', inset: 0, zIndex: 2000 }} onClick={e => { if (e.target === e.currentTarget) setEditingVendor(null); }}>
          {/* Backdrop */}
          <div style={{ position: 'absolute', inset: 0, background: 'rgba(0,0,0,0.5)' }}/>
          {/* Drawer */}
          <div style={{
            position: 'absolute', right: 0, top: 0, bottom: 0, width: 420,
            background: C.dark, borderLeft: `1px solid ${C.darkBorder}`,
            borderRadius: `${RADIUS.xl}px 0 0 ${RADIUS.xl}px`,
            display: 'flex', flexDirection: 'column', zIndex: 1,
            fontFamily: sans,
          }}>
            {/* Drawer header */}
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '18px 20px', borderBottom: `1px solid ${C.darkBorder}`, flexShrink: 0 }}>
              <span style={{ fontFamily: sans, fontSize: 14, fontWeight: 600, color: C.darkText }}>
                {editingVendor === 'new' ? 'New Vendor' : `Edit — ${editingVendor.name}`}
              </span>
              <button onClick={() => setEditingVendor(null)} style={{ background: 'none', border: 'none', borderRadius: RADIUS.md, cursor: 'pointer', color: C.darkMuted, padding: 4, display: 'flex', alignItems: 'center' }}>
                <svg width="13" height="13" viewBox="0 0 12 12" fill="none">
                  <line x1="1" y1="1" x2="11" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
                  <line x1="11" y1="1" x2="1" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
                </svg>
              </button>
            </div>

            {/* Drawer form */}
            <div style={{ flex: 1, overflowY: 'auto', padding: 20 }}>
              <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>

                {/* Name */}
                <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Vendor Name *</span>
                  <input value={editData.name || ''} onChange={e => setEditData(d => ({ ...d, name: e.target.value }))} style={inputSt} placeholder="Vendor name"/>
                </label>

                {/* Status */}
                <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Status</span>
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                    {['Active','On Hold','Prospect','Dropped'].map(s => (
                      <button key={s} onClick={() => setEditData(d => ({ ...d, status: s }))} style={{
                        background: editData.status === s ? `${STATUS_COLOR[s]}22` : 'none',
                        border: `1px solid ${editData.status === s ? STATUS_COLOR[s] : C.darkBorder}`,
                        borderRadius: 999, padding: '5px 14px',
                        fontFamily: sans, fontSize: 12, fontWeight: editData.status === s ? 600 : 400,
                        color: editData.status === s ? STATUS_COLOR[s] : C.darkMuted,
                        cursor: 'pointer', outline: 'none',
                      }}>{s}</button>
                    ))}
                  </div>
                </label>

                {/* Product Types */}
                <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Product Types</span>
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                    {PRODUCT_TYPES.map(t => {
                      const active = (editData.productTypes || []).includes(t);
                      return (
                        <button key={t} onClick={() => setEditData(d => ({
                          ...d, productTypes: active ? d.productTypes.filter(x => x !== t) : [...(d.productTypes || []), t]
                        }))} style={{
                          background: active ? `${TYPE_COLOR[t]}22` : 'none',
                          border: `1px solid ${active ? TYPE_COLOR[t] : C.darkBorder}`,
                          borderRadius: 6, padding: '4px 10px',
                          fontFamily: sans, fontSize: 11, fontWeight: active ? 600 : 400,
                          color: active ? TYPE_COLOR[t] : C.darkMuted,
                          cursor: 'pointer', outline: 'none',
                        }}>{t}</button>
                      );
                    })}
                  </div>
                </label>

                {/* Contact info row */}
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
                  <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                    <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Primary Contact</span>
                    <input value={editData.contact || ''} onChange={e => setEditData(d => ({ ...d, contact: e.target.value }))} style={inputSt} placeholder="Full name"/>
                  </label>
                  <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                    <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Phone</span>
                    <input value={editData.phone || ''} onChange={e => setEditData(d => ({ ...d, phone: e.target.value }))} style={inputSt} placeholder="555-0100" type="tel"/>
                  </label>
                </div>

                <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Email</span>
                  <input value={editData.email || ''} onChange={e => setEditData(d => ({ ...d, email: e.target.value }))} style={inputSt} placeholder="vendor@example.com" type="email"/>
                </label>

                {/* Rating + Payment Terms row */}
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
                  <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                    <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Rating (0–10)</span>
                    <input value={editData.rating ?? ''} onChange={e => setEditData(d => ({ ...d, rating: e.target.value }))} style={inputSt} placeholder="8.5" type="number" min="0" max="10" step="0.5"/>
                  </label>
                  <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                    <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Payment Terms</span>
                    <input value={editData.paymentTerms || ''} onChange={e => setEditData(d => ({ ...d, paymentTerms: e.target.value }))} style={inputSt} placeholder="Net 30, 50% deposit…"/>
                  </label>
                </div>

                {/* Notes */}
                <label style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  <span style={{ fontFamily: sans, fontSize: 11, fontWeight: 600, color: C.darkMuted, letterSpacing: '0.08em', textTransform: 'uppercase' }}>Notes</span>
                  <textarea value={editData.notes || ''} onChange={e => setEditData(d => ({ ...d, notes: e.target.value }))} style={{ ...inputSt, minHeight: 100, resize: 'vertical' }} placeholder="Internal notes about this vendor…"/>
                </label>

              </div>
            </div>

            {/* Drawer footer */}
            <div style={{ padding: '14px 20px', borderTop: `1px solid ${C.darkBorder}`, flexShrink: 0 }}>
              {saveError && <div style={{ fontFamily: sans, fontSize: 12, color: '#E05252', marginBottom: 10 }}>{saveError}</div>}
              <div style={{ display: 'flex', gap: 8 }}>
                <button onClick={saveVendor} disabled={saving} style={{
                  flex: 1, background: C.accent, border: 'none', borderRadius: 999,
                  padding: '10px 0', fontFamily: sans, fontSize: 13, fontWeight: 600,
                  color: '#fff', cursor: saving ? 'default' : 'pointer', outline: 'none',
                  opacity: saving ? 0.7 : 1,
                }}>
                  {saving ? 'Saving…' : editingVendor === 'new' ? 'Create Vendor' : 'Save Changes'}
                </button>
                <button onClick={() => setEditingVendor(null)} style={{
                  background: 'none', border: `1px solid ${C.darkBorder}`, borderRadius: 999,
                  padding: '10px 20px', fontFamily: sans, fontSize: 13,
                  color: C.darkMuted, cursor: 'pointer', outline: 'none',
                }}>Cancel</button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}


function ArchivePage() {
  const { useState: us, useEffect: ue, useRef: ur, useCallback: uc } = React;
  const mono = FONT;

  const MONTHS       = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  const MONTHS_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const DAYS         = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];

  const [data,           setData]           = us(null);
  const [loading,        setLoading]        = us(true);
  const [error,          setError]          = us(null);
  const [modal,          setModal]          = us(null);
  const [query,          setQuery]          = us("");
  const [highlightedName,setHighlightedName]= us(null);
  const [showDropdown,   setShowDropdown]   = us(false);
  const searchRef = ur(null);

  const allProjectNames = React.useMemo(() => {
    if (!data) return [];
    return [...new Set(data.events.filter(e => e.type === "project").map(e => e.projectName))].sort();
  }, [data]);

  const suggestions = query.trim().length > 0
    ? allProjectNames.filter(n => n.toLowerCase().includes(query.trim().toLowerCase()))
    : [];

  const isSearchActive = !!highlightedName;

  const commitSearch = (name) => { setHighlightedName(name); setQuery(name); setShowDropdown(false); };
  const clearSearch  = ()     => { setHighlightedName(null); setQuery(""); setShowDropdown(false); };

  ue(() => {
    const handler = (e) => { if (searchRef.current && !searchRef.current.contains(e.target)) setShowDropdown(false); };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, []);

  const fetched = ur(false);
  const load = uc(async () => {
    setLoading(true); setError(null);
    try {
      const d = await fetchArchiveData();
      setData(d);
    } catch(e) { setError(e.message); }
    setLoading(false);
  }, []);

  ue(() => {
    if (!fetched.current) { fetched.current = true; load(); }
  }, [load]);

  // ── Build timeline nodes ───────────────────────────────────────────────────
  const buildNodes = () => {
    if (!data) return [];
    const { events, startDate, endDate } = data;

    const nodes = [];
    let lastMonth = null;
    let sideCounter = 0;

    // Group project events by date
    const projByDate = {};
    for (const ev of events) {
      if (ev.type !== "project") continue;
      if (!projByDate[ev.dateStr]) projByDate[ev.dateStr] = [];
      projByDate[ev.dateStr].push(ev);
    }

    // Changelog events by date
    const clByDate = {};
    for (const ev of events) {
      if (ev.type !== "changelog") continue;
      clByDate[ev.dateStr] = ev;
    }

    // Get all unique dates sorted
    const allDates = [...new Set(events.map(e => e.dateStr))].sort();

    // Start cap
    nodes.push({ type: "cap", label: "Jan 1 · 2026", key: "cap-start" });

    for (const dateStr of allDates) {
      const d = new Date(dateStr + "T00:00:00");
      const monthKey = `${d.getFullYear()}-${d.getMonth()}`;

      if (monthKey !== lastMonth) {
        lastMonth = monthKey;
        nodes.push({ type: "month", label: `${MONTHS[d.getMonth()]} ${d.getFullYear()}`, key: "month-" + monthKey });
      }

      const projEvs   = projByDate[dateStr];
      const clEntry   = clByDate[dateStr];

      if (projEvs && projEvs.length > 0) {
        const side = sideCounter % 2; sideCounter++;
        nodes.push({ type: "project-row", date: d, dateStr, events: projEvs, side, clEntry, key: "proj-" + dateStr });
      } else if (clEntry) {
        // Changelog-only date — diamond on spine, no project card
        nodes.push({ type: "changelog-only", date: d, dateStr, clEntry, key: "cl-" + dateStr });
      }
    }

    // End cap — yesterday
    const y = data.endDate;
    nodes.push({ type: "cap", label: `${DAYS[y.getDay()]} ${MONTHS_SHORT[y.getMonth()]} ${y.getDate()} · Yesterday`, key: "cap-end" });
    return nodes;
  };

  const nodes = data ? buildNodes() : [];

  // Uses the shared getMilestoneStyle function (same palette as Production Timeline)

  // ── Changelog diamond SVG ──────────────────────────────────────────────────
  const ClDiamond = ({ entry, side }) => (
    <div
      onClick={() => setModal(entry)}
      title={`${entry.rulesFired} automation${entry.rulesFired !== 1 ? "s" : ""} fired — click to view`}
      style={{
        display: "flex", alignItems: "center", gap: 0,
        flexDirection: side === 0 ? "row" : "row-reverse",
        cursor: "pointer",
      }}>
      {/* Thin orange arm */}
      <div style={{ width: 32, height: 1.5, background: C.accent, opacity: 0.6 }} />
      {/* Diamond */}
      <svg width="14" height="14" viewBox="0 0 14 14"
        style={{ filter: "drop-shadow(0 0 3px rgba(125,193,67,0.5))", flexShrink: 0 }}
        onMouseEnter={e => e.currentTarget.style.transform = "scale(1.3)"}
        onMouseLeave={e => e.currentTarget.style.transform = "scale(1)"}
      >
        <polygon points="7,0 14,7 7,14 0,7" fill={C.accent}/>
      </svg>
    </div>
  );

  return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", background: "#1E1E1E", overflow: "hidden" }}>

      {/* ── Header ── */}
      <div style={{ padding: "20px 32px 14px", borderBottom: "1px solid #333", flexShrink: 0, background: "#1E1E1E" }}>
        {/* Title row */}
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 14 }}>
          <div>
            <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.22em", textTransform: "uppercase", color: "#888", marginBottom: 3 }}>Jan 1 2026 — Yesterday</div>
            <div style={{ fontFamily: mono, fontSize: 14, fontWeight: 600, letterSpacing: "0.06em", textTransform: "uppercase", color: "#E8E8E8" }}>Archive</div>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 16 }}>
            {/* Legend */}
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                <div style={{ width: 8, height: 8, background: "#555", borderRadius: "50%" }} />
                <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: "#888" }}>Project Event</span>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                <svg width="8" height="8" viewBox="0 0 10 10"><polygon points="5,0 10,5 5,10 0,5" fill={C.accent}/></svg>
                <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: "#888" }}>Automation Log</span>
              </div>
            </div>
            <button onClick={() => { fetched.current = false; load(); }} style={{
              background: "none", border: "1px solid #333", padding: "6px 14px",
              fontFamily: mono, fontSize: 11,
              color: "#888", cursor: "pointer", borderRadius: 6,
            }}
              onMouseEnter={e => { e.currentTarget.style.borderColor = C.accent; e.currentTarget.style.color = C.accent; }}
              onMouseLeave={e => { e.currentTarget.style.borderColor = "#333"; e.currentTarget.style.color = "#888"; }}
            >↺ Refresh</button>
          </div>
        </div>

        {/* Search bar */}
        <div ref={searchRef} style={{ position: "relative" }}>
          <div style={{
            display: "flex", alignItems: "center",
            border: `1.5px solid ${isSearchActive ? C.accent : "#333"}`,
            background: "#2A2A2A", transition: "border-color 0.15s", borderRadius: 6,
          }}>
            <svg width="14" height="14" viewBox="0 0 20 20" fill="none" stroke={isSearchActive ? C.accent : "#888"}
              strokeWidth="2" style={{ flexShrink: 0, marginLeft: 12 }}>
              <circle cx="8.5" cy="8.5" r="5.5"/><path d="M15 15l-3.5-3.5"/>
            </svg>
            <input
              value={query}
              onChange={e => { setQuery(e.target.value); setShowDropdown(true); if (!e.target.value.trim()) clearSearch(); }}
              onFocus={() => setShowDropdown(true)}
              onKeyDown={e => {
                if (e.key === "Enter") { if (suggestions.length > 0) commitSearch(suggestions[0]); else if (allProjectNames.find(n => n.toLowerCase() === query.toLowerCase())) commitSearch(query); }
                if (e.key === "Escape") clearSearch();
              }}
              placeholder="Search projects…"
              style={{
                flex: 1, border: "none", outline: "none", padding: "9px 10px",
                fontFamily: mono, fontSize: 11, background: "transparent",
                color: "#E8E8E8", letterSpacing: "0.04em",
              }}
            />
            {query && (
              <button onClick={clearSearch} style={{ background: "none", border: "none", cursor: "pointer", padding: "0 12px", color: isSearchActive ? C.accent : "#888", fontSize: 16, lineHeight: 1 }}>×</button>
            )}
            {isSearchActive && (
              <div style={{ padding: "3px 10px", marginRight: 8, background: "rgba(125,193,67,0.15)", fontSize: 10, letterSpacing: "0.16em", textTransform: "uppercase", color: C.accent, fontWeight: 700, borderRadius: 4 }}>Filtering</div>
            )}
          </div>
          {showDropdown && suggestions.length > 0 && (
            <div style={{ position: "absolute", top: "100%", left: 0, right: 0, zIndex: 200, background: "#2A2A2A", border: "1px solid #333", borderTop: "none", maxHeight: 200, overflowY: "auto", boxShadow: "0 4px 16px rgba(0,0,0,0.40)", borderRadius: "0 0 6px 6px" }}>
              {suggestions.map((name, i) => {
                const lower = name.toLowerCase(), q = query.trim().toLowerCase(), idx = lower.indexOf(q);
                return (
                  <div key={i} onMouseDown={e => { e.preventDefault(); commitSearch(name); }}
                    style={{ padding: "9px 14px", cursor: "pointer", fontFamily: mono, fontSize: 11, color: "#E8E8E8", letterSpacing: "0.04em", borderBottom: i < suggestions.length - 1 ? "1px solid #333" : "none" }}
                    onMouseEnter={e => e.currentTarget.style.background = "#333"}
                    onMouseLeave={e => e.currentTarget.style.background = "transparent"}>
                    {name.slice(0, idx)}<span style={{ color: C.accent, fontWeight: 700 }}>{name.slice(idx, idx + q.length)}</span>{name.slice(idx + q.length)}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      </div>

      {/* ── Body ── */}
      <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}
        onClick={e => { if (isSearchActive && !e.target.closest("button, a, input, [data-event-card]")) clearSearch(); }}
      >

        {loading && (
          <div style={{ textAlign: "center", padding: "80px 0", fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: "#888" }}>
            <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block", marginRight: 10, color: C.accent }}>◆</span>
            Loading archive…
          </div>
        )}

        {error && (
          <div style={{ textAlign: "center", padding: "60px 0", fontFamily: mono, fontSize: 11, color: "#E53E3E" }}>{error}</div>
        )}

        {!loading && !error && data && (
          <div style={{ position: "relative", maxWidth: 800, margin: "0 auto", padding: "0 32px" }}>

            {/* Spine */}
            <div style={{
              position: "absolute", left: "50%", top: 0, bottom: 0,
              width: 2, background: C.accent, opacity: 0.5, transform: "translateX(-50%)", zIndex: 0,
            }} />

            {nodes.map(node => {

              // ── Start/End cap ────────────────────────────────────────────
              if (node.type === "cap") {
                return (
                  <div key={node.key} style={{ position: "relative", display: "flex", alignItems: "center", justifyContent: "center", padding: "20px 0", zIndex: 1 }}>
                    <div style={{
                      background: "#1E1E1E", padding: "0 14px",
                      fontFamily: mono, fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase",
                      color: "#888", border: "1px solid #333", lineHeight: "22px", borderRadius: 4,
                    }}>{node.label}</div>
                  </div>
                );
              }

              // ── Month divider ─────────────────────────────────────────────
              if (node.type === "month") {
                return (
                  <div key={node.key} style={{ position: "relative", display: "flex", alignItems: "center", justifyContent: "center", padding: "32px 0 8px", zIndex: 1 }}>
                    <div style={{
                      background: "#1E1E1E", padding: "0 16px",
                      fontFamily: mono, fontSize: 11, letterSpacing: "0.22em", textTransform: "uppercase",
                      color: "#AAA", fontWeight: 600, borderTop: "1px solid #333", paddingTop: 6,
                    }}>{node.label}</div>
                  </div>
                );
              }

              // ── Changelog-only node (diamond on spine, no project card) ──
              if (node.type === "changelog-only") {
                const { date: d, clEntry } = node;
                return (
                  <div key={node.key} style={{ position: "relative", display: "flex", alignItems: "center", padding: "10px 0", zIndex: 1 }}>
                    <div style={{ flex: 1 }} />
                    {/* Spine dot + diamond arm right */}
                    <div style={{ position: "relative", display: "flex", alignItems: "center", flexShrink: 0 }}>
                      <div style={{ width: 10, height: 10, borderRadius: "50%", background: "#1E1E1E", border: `2px solid ${C.accent}`, zIndex: 2, flexShrink: 0 }} />
                      <div style={{ position: "absolute", left: "100%", display: "flex", alignItems: "center" }}>
                        <ClDiamond entry={clEntry} side={0} />
                        <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: C.accent, marginLeft: 6, whiteSpace: "nowrap" }}>
                          {d.getDate()} {MONTHS_SHORT[d.getMonth()]} · {clEntry.rulesFired} fired
                        </span>
                      </div>
                    </div>
                    <div style={{ flex: 1 }} />
                  </div>
                );
              }

              // ── Project row (with optional changelog diamond) ─────────────
              if (node.type === "project-row") {
                const { date: d, events: evs, side, clEntry } = node;

                const dateLabel = (
                  <div style={{ textAlign: side === 0 ? "right" : "left" }}>
                    <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: "#888" }}>{DAYS[d.getDay()]}</div>
                    <div style={{ fontFamily: mono, fontSize: 26, fontWeight: 700, color: "#E8E8E8", lineHeight: 1, letterSpacing: "-0.01em" }}>{d.getDate()}</div>
                    <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: "#888" }}>{MONTHS_SHORT[d.getMonth()]}</div>
                  </div>
                );

                const eventCards = (
                  <div style={{ display: "flex", flexDirection: "column", gap: 6, alignItems: side === 0 ? "flex-start" : "flex-end" }}>
                    {evs.map((ev, ei) => {
                      const ms      = getMilestoneStyle(ev.label);
                      const color   = ms.color;
                      const isEnd   = ev.label.endsWith("(End)");
                      const isStart = ev.label.endsWith("(Start)");
                      const base    = ev.fieldName || ev.label.replace(/ \(Start\)$| \(End\)$/, "");
                      const isHighlighted = !isSearchActive || ev.projectName === highlightedName;
                      const isDimmed      = isSearchActive  && ev.projectName !== highlightedName;
                      return (
                        <div key={ei} data-event-card style={{ display: "flex", flexDirection: "column", gap: 3, alignItems: side === 0 ? "flex-start" : "flex-end", opacity: isDimmed ? 0.18 : 1, transition: "opacity 0.25s", borderRadius: 8, padding: "6px 8px" }}>
                          <div style={{
                            background: color, color: "#fff",
                            padding: "6px 14px", height: 34, display: "flex", alignItems: "center", gap: 8, maxWidth: 280,
                            borderRadius: 17, boxShadow: "0 2px 4px rgba(0,0,0,0.3)",
                          }}>
                            <span style={{ fontFamily: mono, fontSize: 9, letterSpacing: "0.14em", fontWeight: 700, textTransform: "uppercase", opacity: 0.85, background: "rgba(0,0,0,0.18)", padding: "2px 5px", flexShrink: 0, borderRadius: 4 }}>
                              {isEnd ? "END" : isStart ? "START" : "DATE"}
                            </span>
                            <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase", fontWeight: 600 }}>{base}</span>
                          </div>
                          <div style={{ fontFamily: mono, fontSize: 10, color: "#AAA", letterSpacing: "0.04em", paddingLeft: side === 0 ? 10 : 0, paddingRight: side === 1 ? 10 : 0 }}>
                            {ev.projectName}
                            {ev.status && <span style={{ fontFamily: mono, fontSize: 10, color: "#888", letterSpacing: "0.1em", textTransform: "uppercase", marginLeft: 8 }}>{ev.status}</span>}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                );

                // Changelog diamond — on the opposite side of events
                const clSide = side === 0 ? 1 : 0;

                return (
                  <div key={node.key} style={{ position: "relative", display: "flex", alignItems: "center", padding: "18px 0", gap: 0, zIndex: 1 }}>
                    {/* Left half */}
                    <div style={{ flex: 1, display: "flex", justifyContent: "flex-end", paddingRight: 24 }}>
                      {side === 1 ? eventCards : dateLabel}
                    </div>

                    {/* Center dot */}
                    <div style={{
                      width: 14, height: 14, borderRadius: "50%", flexShrink: 0,
                      background: "#1E1E1E", border: `2.5px solid ${C.accent}`, zIndex: 2,
                      boxShadow: side === 0
                        ? `6px 0 0 0 rgba(125,193,67,0.3), 7px 0 0 0 rgba(125,193,67,0.3)`
                        : `-6px 0 0 0 rgba(125,193,67,0.3), -7px 0 0 0 rgba(125,193,67,0.3)`,
                    }} />

                    {/* Right half */}
                    <div style={{ flex: 1, paddingLeft: 24, display: "flex", alignItems: "center", justifyContent: "flex-start" }}>
                      <div style={{ flex: 1 }}>
                        {side === 0 ? eventCards : dateLabel}
                      </div>
                      {/* Changelog diamond branching off to the far right if events on right, else far left */}
                      {clEntry && side === 0 && (
                        <div style={{ display: "flex", alignItems: "center", gap: 6, marginLeft: 16 }}>
                          <ClDiamond entry={clEntry} side={0} />
                          <span style={{ fontFamily: mono, fontSize: 10, color: C.accent, letterSpacing: "0.1em", textTransform: "uppercase" }}>{clEntry.rulesFired} fired</span>
                        </div>
                      )}
                    </div>

                    {/* Changelog diamond on the left when events are on left */}
                    {clEntry && side === 1 && (
                      <div style={{ position: "absolute", left: 0, top: "50%", transform: "translateY(-50%)", display: "flex", alignItems: "center", gap: 6, flexDirection: "row-reverse" }}>
                        <ClDiamond entry={clEntry} side={1} />
                        <span style={{ fontFamily: mono, fontSize: 10, color: C.accent, letterSpacing: "0.1em", textTransform: "uppercase" }}>{clEntry.rulesFired} fired</span>
                      </div>
                    )}
                  </div>
                );
              }

              return null;
            })}
          </div>
        )}

        {!loading && !error && data && data.events.length === 0 && (
          <div style={{ textAlign: "center", padding: "80px 0", fontFamily: mono, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: "#888" }}>
            No archived events found between Jan 1 2026 and yesterday.
          </div>
        )}
      </div>

      {/* ── Changelog Modal ── */}
      {modal && (
        <div
          onClick={() => setModal(null)}
          style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div
            onClick={e => e.stopPropagation()}
            style={{ background: C.white, width: "min(640px, 90vw)", maxHeight: "70vh", display: "flex", flexDirection: "column", boxShadow: "0 20px 60px rgba(0,0,0,0.25)", borderRadius: 12 }}>

            {/* Modal header */}
            <div style={{ padding: "20px 24px", borderBottom: `1px solid ${C.border}`, display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
              <div>
                <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.2em", textTransform: "uppercase", color: C.muted, marginBottom: 3 }}>Automation Log</div>
                <div style={{ fontFamily: mono, fontSize: 13, fontWeight: 600, color: C.text, letterSpacing: "0.06em" }}>{modal.dateStr}</div>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                {modal.rulesFired > 0 && (
                  <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: C.accent, border: `1px solid ${C.accent}`, padding: "3px 10px" }}>
                    {modal.rulesFired} fired
                  </span>
                )}
                {modal.errors && (
                  <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: "#E53E3E", border: "1px solid #E53E3E", padding: "3px 10px" }}>
                    errors
                  </span>
                )}
                <button onClick={() => setModal(null)} style={{ background: "none", border: "none", fontSize: 20, cursor: "pointer", color: C.muted, lineHeight: 1, padding: "0 4px" }}>×</button>
              </div>
            </div>

            {/* Modal body */}
            <div style={{ flex: 1, overflowY: "auto", padding: "20px 24px" }}>
              {modal.changes ? (
                <pre style={{ fontFamily: MONO, fontSize: 10, color: C.text, lineHeight: 1.9, margin: 0, whiteSpace: "pre-wrap", letterSpacing: "0.03em" }}>
                  {modal.changes}
                </pre>
              ) : (
                <div style={{ fontFamily: mono, fontSize: 11, color: C.muted }}>No changes recorded for this day.</div>
              )}

              {modal.errors && (
                <>
                  <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: "#E53E3E", marginTop: 20, marginBottom: 8 }}>Errors</div>
                  <pre style={{ fontFamily: MONO, fontSize: 11, color: "#E53E3E", lineHeight: 1.8, margin: 0, whiteSpace: "pre-wrap" }}>
                    {modal.errors}
                  </pre>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ─── AUTOMATIONS PANEL ────────────────────────────────────────────────────────
function AutomationsPanel({ mono, col, onNotify }) {
  const [tab, setTab]           = React.useState("rules");      // "rules" | "changelog"
  const [rules, setRules]       = React.useState(null);         // null=loading
  const [changelog, setChangelog] = React.useState(null);
  const [error, setError]       = React.useState(null);
  const [toggling, setToggling] = React.useState({});           // {pageId: bool}
  const [deleting, setDeleting] = React.useState({});
  const [running,  setRunning]  = React.useState({});           // {pageId: bool}
  // Surge flame whenever an automation fires
  React.useEffect(() => {
    if (Object.values(running).some(Boolean))
      window.dispatchEvent(new CustomEvent("flame-surge", { detail: { hold: false } }));
  }, [running]);
  const [runResult, setRunResult] = React.useState({});         // {pageId: {ok, msg}}

  const fetchRules = React.useCallback(async () => {
    setError(null); setRules(null);
    try {
      const pages = await queryAll(DB.rules);
      const parsed = pages
        .filter(p => !p.archived)
        .map(p => {
          const props = p.properties || {};
          const actionConfigRaw = props["Action Config"]?.rich_text?.[0]?.plain_text || "{}";
          let actionConfig = {};
          try { actionConfig = JSON.parse(actionConfigRaw); } catch {}
          return {
            pageId:       p.id,
            name:         props.Name?.title?.[0]?.plain_text || "Unnamed",
            description:  props.Description?.rich_text?.[0]?.plain_text || "",
            trigger:      props.Trigger?.select?.name || "",
            triggerConfig:props["Trigger Config"]?.rich_text?.[0]?.plain_text || "{}",
            action:       props.Action?.select?.name || "",
            instruction:  actionConfig.instruction || actionConfig.message || "",
            enabled:      props.Enabled?.checkbox ?? false,
            lastFired:    props["Last Fired"]?.date?.start || null,
            fireCount:    props["Fire Count"]?.number || 0,
          };
        });
      setRules(parsed);
    } catch(e) { setError(e.message); setRules([]); }
  }, []);

  const fetchChangelog = React.useCallback(async () => {
    setError(null); setChangelog(null);
    try {
      const pages = await queryAll(DB.changelog);
      const parsed = pages
        .sort((a, b) => {
          const da = a.properties?.Date?.title?.[0]?.plain_text || "";
          const db_ = b.properties?.Date?.title?.[0]?.plain_text || "";
          return db_ > da ? 1 : -1;
        })
        .slice(0, 30)
        .map(p => {
          const props = p.properties || {};
          return {
            date:        props.Date?.title?.[0]?.plain_text || "?",
            changes:     props.Changes?.rich_text?.map(r => r.plain_text).join("") || "",
            rulesFired:  props["Rules Fired"]?.number || 0,
            errors:      props.Errors?.rich_text?.[0]?.plain_text || "",
          };
        });
      setChangelog(parsed);
    } catch(e) { setError(e.message); setChangelog([]); }
  }, []);

  // Load on first visit per tab
  const rulesFetched     = React.useRef(false);
  const changelogFetched = React.useRef(false);

  React.useEffect(() => {
    if (tab === "rules" && !rulesFetched.current) {
      rulesFetched.current = true;
      fetchRules();
    }
    if (tab === "changelog" && !changelogFetched.current) {
      changelogFetched.current = true;
      fetchChangelog();
    }
  }, [tab, fetchRules, fetchChangelog]);

  const handleToggle = async (rule) => {
    setToggling(t => ({ ...t, [rule.pageId]: true }));
    try {
      await fetch(`${WORKER_URL}/page/${rule.pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: { Enabled: { checkbox: !rule.enabled } } }),
      });
      setRules(rs => rs.map(r => r.pageId === rule.pageId ? { ...r, enabled: !r.enabled } : r));
    } catch(e) { setError(e.message); }
    setToggling(t => ({ ...t, [rule.pageId]: false }));
  };

  const handleRun = async (rule) => {
    if (running[rule.pageId]) return;

    const instruction = rule.instruction ||
      (rule.action === "post_to_coordinator" ? `Post a notification to the inbox: "${rule.description}"` :
       rule.description || "Execute this automation rule.");

    setRunning(r => ({ ...r, [rule.pageId]: true }));
    setRunResult(r => ({ ...r, [rule.pageId]: null }));

    try {
      // ── FAST PATH: Template resolution in JS — zero API calls ──────────────
      // If instruction contains {{FieldName}} placeholders, resolve them directly
      // by querying Notion and substituting real values. No Claude needed.
      const templateVars = [...instruction.matchAll(/\{\{([^}]+)\}\}/g)].map(m => m[1].trim());

      if (templateVars.length > 0) {
        // Determine which DB to query based on field names in the template
        const inventoryFields = templateVars.some(v =>
          /warehouse|inventory|units|stock|qty|quantity|count/i.test(v) ||
          /ext\.|ca |or |tins|jars|bags/i.test(v)
        );
        const projectFields = templateVars.some(v =>
          /status|vendor|project|name|priority|market/i.test(v)
        );
        const sourceDb = inventoryFields ? DB.skus : projectFields ? DB.projects : DB.skus;

        // Query all rows (let instruction hint at a filter — look for "low", "less than", threshold keywords)
        const lowMatch = instruction.match(/(?:less than|under|below|low.*?)(\d+)/i);
        const threshold = lowMatch ? parseInt(lowMatch[1]) : null;

        // Find which numeric field to filter on (first {{field}} that looks like a number column)
        const numericPlaceholder = templateVars.find(v =>
          /warehouse|inventory|units|stock|qty|count|ext\.|ca |or /i.test(v)
        );

        let filter;
        if (threshold !== null && numericPlaceholder) {
          filter = {
            property: numericPlaceholder,
            number: { less_than: threshold }
          };
        }

        // Fetch rows
        const pages = await queryAll(sourceDb, filter);

        if (!pages.length) {
          setRunResult(r => ({ ...r, [rule.pageId]: { ok: true, msg: "No matching rows found" } }));
          setRunning(r => ({ ...r, [rule.pageId]: false }));
          setTimeout(() => setRunResult(r => ({ ...r, [rule.pageId]: null })), 4000);
          return;
        }

        // Build conversational action item report — one entry per page
        const items = [];
        for (const page of pages) {
          const props = page.properties || {};

          // Always find title by type
          const titleKey = Object.keys(props).find(k => props[k].type === "title");
          const skuName = titleKey ? readProp(props[titleKey]) : null;
          if (!skuName) continue;

          // Find the warehouse quantity field — match any key containing warehouse/ext
          const warehouseKey = Object.keys(props).find(k =>
            /ext\.?\s*warehouse|external\s*warehouse|ext\s*wh/i.test(k) && props[k].type === "number"
          ) || Object.keys(props).find(k =>
            /warehouse/i.test(k) && props[k].type === "number"
          );
          const qty = warehouseKey != null ? readProp(props[warehouseKey]) : null;

          items.push({ skuName, qty });
        }

        if (!items.length) {
          setRunResult(r => ({ ...r, [rule.pageId]: { ok: true, msg: "No matching rows found" } }));
          setRunning(r => ({ ...r, [rule.pageId]: false }));
          setTimeout(() => setRunResult(r => ({ ...r, [rule.pageId]: null })), 4000);
          return;
        }

        // Sort by qty ascending so most critical are first
        items.sort((a, b) => (a.qty ?? Infinity) - (b.qty ?? Infinity));

        const today = new Date().toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric" });
        const critical = items.filter(i => i.qty !== null && i.qty < 50);
        const low      = items.filter(i => i.qty !== null && i.qty >= 50);
        const unknown  = items.filter(i => i.qty === null);

        let fullMessage = `📦 Inventory Action Required — ${today}\n\n`;
        fullMessage += `${items.length} SKU${items.length !== 1 ? "s" : ""} flagged for low external warehouse stock. `;
        if (critical.length) fullMessage += `${critical.length} ${critical.length === 1 ? "is" : "are"} critically low (under 50 units). `;
        fullMessage += `Production orders should be initiated promptly.\n\n`;

        if (critical.length) {
          fullMessage += `🔴 Critical (under 50 units):\n`;
          fullMessage += critical.map(i => `  • ${i.skuName} — ${i.qty} units`).join("\n") + "\n\n";
        }
        if (low.length) {
          fullMessage += `🟡 Low stock:\n`;
          fullMessage += low.map(i => `  • ${i.skuName} — ${i.qty} units`).join("\n") + "\n\n";
        }
        if (unknown.length) {
          fullMessage += `⚪ No warehouse data on file:\n`;
          fullMessage += unknown.map(i => `  • ${i.skuName}`).join("\n") + "\n\n";
        }

        fullMessage += `Action: Review each SKU, check for any POs already in flight, and initiate new production orders where needed. Update inventory records once orders are confirmed.`;

        // Use postNotification() helper — consistent + has error handling
        const notifResult = await postNotification({ message: fullMessage, source: rule.name || "Automation", type: "alert" });
        if (notifResult?.error) throw new Error(`Inbox post failed: ${notifResult.error}`);

        // Update Fire Count
        const newCount = (rule.fireCount || 0) + 1;
        await fetch(`${WORKER_URL}/page/${rule.pageId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ properties: {
            "Last Fired": { date: { start: new Date().toISOString() } },
            "Fire Count": { number: newCount },
          }})
        });
        setRules(rs => rs.map(r => r.pageId === rule.pageId ? { ...r, fireCount: newCount } : r));
        const successMsg = `${items.length} SKU${items.length !== 1 ? "s" : ""} → 1 notification posted`;
        setRunResult(r => ({ ...r, [rule.pageId]: { ok: true, msg: successMsg } }));
        onNotify?.();                // increment badge + refresh inbox if open
        await writeChangelog(rule.name, `${items.length} SKU${items.length !== 1 ? "s" : ""} below threshold, alert posted to inbox`);
        setRunning(r => ({ ...r, [rule.pageId]: false }));
        setTimeout(() => setRunResult(r => ({ ...r, [rule.pageId]: null })), 5000);
        return;
      }

      // ── SLOW PATH: Claude agentic loop for complex instructions ────────────
      // Only reached when instruction has no {{template}} vars and needs reasoning.
      // Uses module-level AUTO_TOOLS + AUTOMATION_SYSTEM defined at top of file.
      let notificationPosted = false;

      const messages = [{ role: "user", content: instruction }];
      let summary = "";
      let iterations = 0;

      while (iterations < 8) {
        iterations++;
        const res = await fetch(ANTHROPIC_API, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ model: "claude-haiku-4-5-20251001", max_tokens: 1500, system: AUTOMATION_SYSTEM, tools: AUTO_TOOLS, messages }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error?.message || `API ${res.status}`);

        const content = data.content || [];
        messages.push({ role: "assistant", content });
        const txt = content.filter(b => b.type === "text").map(b => b.text).join(" ").trim();
        if (txt) summary = cleanChangelogSummary(txt);
        if (data.stop_reason === "end_turn") break;

        if (data.stop_reason === "tool_use") {
          const toolResults = await Promise.all(
            content.filter(b => b.type === "tool_use").map(async (tb) => {
              let result;
              try {
                if (tb.name === "post_notification") {
                  await postNotification({ message: tb.input.message, source: rule.name, type: tb.input.type || "alert" });
                  notificationPosted = true;
                  result = { ok: true };
                } else {
                  result = { results: await queryAll(tb.input.database_id, tb.input.filter) };
                }
              } catch (e) { result = { error: e.message }; }
              return { type: "tool_result", tool_use_id: tb.id, content: JSON.stringify(result) };
            })
          );
          messages.push({ role: "user", content: toolResults });
          continue;
        }
        break;
      }

      // Update Fire Count
      const newCount = (rule.fireCount || 0) + 1;
      await fetch(`${WORKER_URL}/page/${rule.pageId}`, {
        method: "PATCH", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: {
          "Last Fired": { date: { start: new Date().toISOString() } },
          "Fire Count": { number: newCount },
        }}),
      });
      setRules(rs => rs.map(r => r.pageId === rule.pageId ? { ...r, fireCount: newCount } : r));
      if (notificationPosted) onNotify?.();
      const changelogNote = notificationPosted
        ? (summary || "executed, posted alert to inbox")
        : (summary || "executed — no notification posted");
      setRunResult(r => ({ ...r, [rule.pageId]: { ok: true, msg: changelogNote.slice(0, 60) } }));
      await writeChangelog(rule.name, changelogNote);

    } catch(e) {
      await writeChangelog(rule.name, `failed — ${e.message}`, true);
      setRunResult(r => ({ ...r, [rule.pageId]: { ok: false, msg: e.message.slice(0, 60) } }));
    }

    setRunning(r => ({ ...r, [rule.pageId]: false }));
    setTimeout(() => setRunResult(r => ({ ...r, [rule.pageId]: null })), 5000);
  };

  const handleDelete = async (rule) => {
    if (!window.confirm(`Delete rule "${rule.name}"?`)) return;
    setDeleting(d => ({ ...d, [rule.pageId]: true }));
    try {
      await fetch(`${WORKER_URL}/page/${rule.pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ archived: true }),
      });
      setRules(rs => rs.filter(r => r.pageId !== rule.pageId));
    } catch(e) { setError(e.message); }
    setDeleting(d => ({ ...d, [rule.pageId]: false }));
  };

  const triggerLabel = (t) => ({
    status_change: "Status Change",
    field_change:  "Field Change",
    page_created:  "Page Created",
  }[t] || t);

  const actionLabel = (a) => ({
    sync_po_to_inventory: "Sync PO → Inventory",
    update_field:         "Update Field",
    post_to_coordinator:  "Post to Coordinator",
  }[a] || a);

  const btnStyle = (active) => ({
    padding: "8px 20px", border: `1.5px solid ${col.accent}`, borderRadius: 999,
    background: active ? col.accent : "transparent",
    fontFamily: mono, fontSize: 11,
    color: active ? "#fff" : col.accent, cursor: "pointer", transition: "all 0.15s", outline: "none",
  });

  const emptyGlyphs = (
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 0 }}>
      <style>{`
        @keyframes auto-pulse-0 { 0%,100%{opacity:0.15} 16%{opacity:1} }
        @keyframes auto-pulse-1 { 0%,100%{opacity:0.15} 33%{opacity:1} }
        @keyframes auto-pulse-2 { 0%,100%{opacity:0.15} 50%{opacity:1} }
        @keyframes auto-pulse-3 { 0%,100%{opacity:0.15} 66%{opacity:1} }
        @keyframes auto-pulse-4 { 0%,100%{opacity:0.15} 83%{opacity:1} }
        @keyframes auto-connector { 0%{opacity:0.08} 50%{opacity:0.35} 100%{opacity:0.08} }
      `}</style>
      <svg width="22" height="22" viewBox="0 0 22 22" style={{ animation: "auto-pulse-0 3.6s ease-in-out infinite" }}>
        <polygon points="11,2 20,11 11,20 2,11" fill={col.accent}/>
      </svg>
      <svg width="2" height="18" style={{ animation: "auto-connector 3.6s ease-in-out infinite", animationDelay: "0.3s" }}>
        <line x1="1" y1="0" x2="1" y2="18" stroke={col.accent} strokeWidth="1.5" strokeDasharray="3 3"/>
      </svg>
      <div style={{ display: "flex", alignItems: "center", gap: 0 }}>
        {[1,2,3].map((_, i) => (
          <React.Fragment key={i}>
            {i > 0 && <svg width="28" height="2" style={{ animation: "auto-connector 3.6s ease-in-out infinite", animationDelay: `${0.4 + i * 0.15}s` }}><line x1="0" y1="1" x2="28" y2="1" stroke={col.accent} strokeWidth="1.5" strokeDasharray="3 3"/></svg>}
            <svg width="18" height="18" viewBox="0 0 22 22" style={{ animation: `auto-pulse-${i+1} 3.6s ease-in-out infinite`, animationDelay: `${0.4 + i * 0.2}s` }}>
              <polygon points="11,2 20,11 11,20 2,11" fill={col.accent}/>
            </svg>
          </React.Fragment>
        ))}
      </div>
      <svg width="2" height="18" style={{ animation: "auto-connector 3.6s ease-in-out infinite", animationDelay: "1.1s" }}>
        <line x1="1" y1="0" x2="1" y2="18" stroke={col.accent} strokeWidth="1.5" strokeDasharray="3 3"/>
      </svg>
      <svg width="22" height="22" viewBox="0 0 22 22" style={{ animation: "auto-pulse-4 3.6s ease-in-out infinite", animationDelay: "1.4s" }}>
        <polygon points="11,2 20,11 11,20 2,11" fill={col.accent}/>
      </svg>
    </div>
  );

  return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden" }}>

      {/* Single toggle pill + refresh */}
      <div style={{ padding: "16px 24px 0", borderBottom: `1px solid ${col.border}`, paddingBottom: 12, display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
          {[{ id: "rules", label: "Rules" }, { id: "changelog", label: "Changelog" }].map(({ id, label }) => (
            <button key={id} onClick={() => {
              setTab(id);
              if (id === "changelog" && !changelogFetched.current) { changelogFetched.current = true; fetchChangelog(); }
              if (id === "rules"     && !rulesFetched.current)     { rulesFetched.current = true;     fetchRules(); }
            }} style={{
              background: "none", border: "none", padding: 0, cursor: "pointer", outline: "none",
              fontFamily: mono, fontSize: 11, fontWeight: 600,
              color: tab === id ? col.accent : "#9E9890",
              transition: "color 0.18s",
            }}>{label}</button>
          ))}
        </div>

        <button
          onClick={() => { if (tab === "rules") { rulesFetched.current = false; fetchRules(); } else { changelogFetched.current = false; fetchChangelog(); } }}
          style={{ background: "none", border: `1px solid ${col.border}`, padding: "8px 16px", fontFamily: mono, fontSize: 11, color: col.muted, cursor: "pointer", borderRadius: 6 }}>
          Refresh
        </button>
      </div>

      {/* ── Rules tab ── */}
      {tab === "rules" && (
        <div style={{ flex: 1, overflowY: "auto", display: "flex", flexDirection: "column", alignItems: "center", padding: "40px 32px 32px" }}>
          {error && <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, marginBottom: 16 }}>Error: {error}</div>}

          {/* Pipeline animation — always visible */}
          {emptyGlyphs}

          {/* Loading */}
          {rules === null && (
            <div style={{ marginTop: 32, fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: col.muted }}>Loading…</div>
          )}

          {/* Empty hint */}
          {rules !== null && rules.length === 0 && (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 10, marginTop: 32 }}>
              <div style={{ fontFamily: mono, fontSize: 14, fontWeight: 600, letterSpacing: "0.06em", textTransform: "uppercase", color: col.text }}>No rules yet</div>
              <div style={{ fontFamily: mono, fontSize: 11, color: col.muted, letterSpacing: "0.06em", maxWidth: 300, textAlign: "center", lineHeight: 1.9 }}>
                Use the Coordinator chat to build automations. Try: "When a project status changes to Received, sync the PO to inventory."
              </div>
            </div>
          )}

          {/* Automation pills */}
          {rules !== null && rules.length > 0 && (
            <div style={{ marginTop: 36, display: "flex", flexWrap: "wrap", gap: 10, justifyContent: "center", maxWidth: 600 }}>
              {rules.map(rule => {
                const active   = rule.enabled;
                const spinning = !!toggling[rule.pageId];
                return (
                  <div key={rule.pageId} style={{ position: "relative", display: "inline-flex", flexDirection: "column", alignItems: "center", gap: 4 }}>
                    <button
                      onClick={() => handleToggle(rule)}
                      disabled={spinning}
                      title={rule.instruction || rule.description || (active ? "Click to deactivate" : "Click to activate")}
                      style={{
                        display: "flex", alignItems: "center", gap: 8,
                        padding: "11px 20px",
                        borderRadius: 999,
                        border: active ? "none" : `1.5px solid #C8C3BB`,
                        background: active ? col.accent : "#ECEAE6",
                        cursor: spinning ? "default" : "pointer",
                        opacity: spinning ? 0.6 : 1,
                        transition: "all 0.2s",
                        outline: "none",
                      }}>
                      {/* Small diamond glyph */}
                      <svg width="7" height="7" viewBox="0 0 10 10" style={{ flexShrink: 0, opacity: active ? 1 : 0.5 }}>
                        <polygon points="5,0 10,5 5,10 0,5" fill={active ? "#fff" : col.accent}/>
                      </svg>
                      {/* Name */}
                      <span style={{
                        fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase",
                        color: active ? "#fff" : col.accent, fontWeight: 600,
                      }}>
                        {rule.name}
                      </span>
                      {/* State label */}
                      <span style={{
                        fontFamily: mono, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase",
                        color: active ? "rgba(255,255,255,0.65)" : "#9E9890",
                        borderLeft: `1px solid ${active ? "rgba(255,255,255,0.3)" : "#C8C3BB"}`,
                        paddingLeft: 8, marginLeft: 2,
                      }}>
                        {active ? "Active" : "Inactive"}
                      </span>
                    </button>

                    {/* Instruction preview — shown below pill when it has one */}
                    {rule.instruction && (
                      <div style={{
                        fontFamily: mono, fontSize: 10, color: col.muted, letterSpacing: "0.04em",
                        maxWidth: 240, textAlign: "center", lineHeight: 1.5,
                        overflow: "hidden", display: "-webkit-box",
                        WebkitLineClamp: 2, WebkitBoxOrient: "vertical",
                      }}>
                        {rule.instruction}
                      </div>
                    )}

                    {/* Delete × — appears on hover */}
                    <button
                      onClick={() => handleDelete(rule)}
                      disabled={!!deleting[rule.pageId]}
                      title="Delete rule"
                      style={{
                        position: "absolute", top: -6, right: -6,
                        width: 16, height: 16, borderRadius: "50%",
                        background: "#C8C3BB", border: "none",
                        display: "flex", alignItems: "center", justifyContent: "center",
                        cursor: "pointer", fontSize: 9, color: "#fff", lineHeight: 1,
                        opacity: 0, transition: "opacity 0.15s",
                        pointerEvents: "none",
                      }}
                      className="rule-delete-btn">
                      ×
                    </button>

                    {/* Play button — only on active rules, appears on hover */}
                    {active && (
                      <button
                        onClick={e => { e.stopPropagation(); handleRun(rule); }}
                        disabled={!!running[rule.pageId]}
                        title="Run now"
                        style={{
                          position: "absolute", top: -6, left: -6,
                          width: 20, height: 20, borderRadius: "50%",
                          background: col.accent, border: "2px solid #fff",
                          display: "flex", alignItems: "center", justifyContent: "center",
                          cursor: running[rule.pageId] ? "default" : "pointer",
                          opacity: 0, transition: "opacity 0.15s, transform 0.15s",
                          pointerEvents: "none",
                          boxShadow: "0 2px 8px rgba(255,72,0,0.4)",
                        }}
                        className="rule-play-btn">
                        {running[rule.pageId]
                          ? <span style={{ display: "inline-block", animation: "spin 0.8s linear infinite", fontSize: 8, color: "#fff", lineHeight: 1 }}>◆</span>
                          : <svg width="7" height="8" viewBox="0 0 7 8" fill="#fff"><polygon points="0,0 7,4 0,8"/></svg>
                        }
                      </button>
                    )}

                    {/* Run result toast */}
                    {runResult[rule.pageId] && (
                      <div style={{
                        position: "absolute", bottom: "calc(100% + 8px)", left: "50%",
                        transform: "translateX(-50%)",
                        background: runResult[rule.pageId].ok ? col.accent : "#C0392B",
                        color: "#fff",
                        fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase",
                        padding: "5px 12px", borderRadius: 4, whiteSpace: "nowrap",
                        pointerEvents: "none",
                        animation: "fadeIn 0.15s ease",
                      }}>
                        {runResult[rule.pageId].msg}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}

          {/* Hover style for delete btn */}
          <style>{`
            div:hover > .rule-delete-btn { opacity: 1 !important; pointer-events: auto !important; }
            div:hover > .rule-play-btn   { opacity: 1 !important; pointer-events: auto !important; }
            .rule-play-btn:hover         { transform: scale(1.15) !important; }
            @keyframes fadeIn { from { opacity: 0; transform: translateX(-50%) translateY(4px); } to { opacity: 1; transform: translateX(-50%) translateY(0); } }
          `}</style>

          {/* Fire count footer — small meta per pill on hover would be nice but keep it clean */}
          {rules !== null && rules.length > 0 && (
            <div style={{ marginTop: 24, fontFamily: mono, fontSize: 10, color: col.muted, letterSpacing: "0.1em", textAlign: "center", lineHeight: 2 }}>
              {rules.filter(r => r.enabled).length} active · {rules.filter(r => !r.enabled).length} inactive · {rules.reduce((s, r) => s + r.fireCount, 0)} total fires
            </div>
          )}
        </div>
      )}

      {/* ── Changelog tab ── */}
      {tab === "changelog" && (
        <div style={{ flex: 1, overflowY: "auto", padding: "24px 32px" }}>
          {error && <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, marginBottom: 16 }}>Error: {error}</div>}

          {changelog === null && (
            <div style={{ display: "flex", justifyContent: "center", padding: "60px 0" }}>
              <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: col.muted }}>Loading…</div>
            </div>
          )}

          {changelog !== null && changelog.length === 0 && (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 10, paddingTop: 80 }}>
              <div style={{ fontFamily: mono, fontSize: 12, fontWeight: 600, letterSpacing: "0.1em", textTransform: "uppercase", color: col.text }}>No entries yet</div>
              <div style={{ fontFamily: mono, fontSize: 11, color: col.muted, letterSpacing: "0.06em", textAlign: "center" }}>Changes will appear here once automations start firing.</div>
            </div>
          )}

          {changelog !== null && changelog.length > 0 && (
            <div style={{ display: "flex", flexDirection: "column", gap: 16, maxWidth: 720 }}>
              {changelog.map((entry, i) => (
                <div key={i} style={{ borderBottom: `1px solid ${col.border}`, paddingBottom: 16 }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 8 }}>
                    <div style={{ fontFamily: mono, fontSize: 10, fontWeight: 600, color: col.text, letterSpacing: "0.08em" }}>{entry.date}</div>
                    {entry.rulesFired > 0 && (
                      <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: col.accent, border: `1px solid ${col.accent}`, padding: "1px 8px", borderRadius: 999 }}>
                        {entry.rulesFired} fired
                      </span>
                    )}
                    {entry.errors && (
                      <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase", color: "#E53E3E", border: "1px solid #E53E3E", padding: "1px 8px", borderRadius: 999 }}>
                        errors
                      </span>
                    )}
                  </div>
                  <pre style={{
                    fontFamily: mono, fontSize: 11, color: col.muted, lineHeight: 1.9,
                    margin: 0, whiteSpace: "pre-wrap", letterSpacing: "0.04em",
                  }}>
                    {entry.changes || "(no entries)"}
                  </pre>
                  {entry.errors && (
                    <pre style={{ fontFamily: MONO, fontSize: 11, color: "#E53E3E", lineHeight: 1.7, margin: "8px 0 0", whiteSpace: "pre-wrap" }}>
                      {entry.errors}
                    </pre>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ─── DESIGN MANAGER ───────────────────────────────────────────────────────────

// ─── INVENTORY MANAGER ────────────────────────────────────────────────────────
function InventoryManager({ skuVersion = 0, onMutate = () => {}, invTab, setInvTab }) {
  // invTab / setInvTab received as props from App
  // ── Inventory table state ──────────────────────────────────────────────────
  const [rows,       setRows]       = React.useState(null);
  const [numCols,    setNumCols]    = React.useState([]);   // array of number field names
  const [schema,     setSchema]     = React.useState(null); // {titleKey, skuKey}
  const [error,      setError]      = React.useState(null);
  const [saving,     setSaving]     = React.useState({});
  const [editCell,   setEditCell]   = React.useState(null); // {pageId, field, value}
  const [sortCol,    setSortCol]    = React.useState("productCode");
  const [sortDir,    setSortDir]    = React.useState("asc");
  const [search,     setSearch]     = React.useState("");
  const [showAdd,    setShowAdd]    = React.useState(false);
  const [addForm,    setAddForm]    = React.useState({ productCode: "", fileTag: "", type: "" });
  const [addSaving,  setAddSaving]  = React.useState(false);
  const [addError,   setAddError]   = React.useState(null);
  const [selectOptions, setSelectOptions] = React.useState([]);
  const [filterType,    setFilterType]    = React.useState(null);
  // ── Analysis tab state ─────────────────────────────────────────────────────
  const [analysisData, setAnalysisData]   = React.useState(null);
  const [analysisLoading, setAnalysisLoading] = React.useState(false);
  const [analysisError,   setAnalysisError]   = React.useState(null);

  const mono = FONT;
  const { w: winW } = useWindowSize();
  const isMobile = winW < BP.mobile;
  const isTablet = winW < BP.tablet;
  const col = {
    bg: "#1E1E1E", surface: "#252525", border: "#333", border2: "#444",
    text: "#E8E8E8", muted: "#888", accent: C.accent, accentDim: C.accentDim,
    card: "#2D2D2D", toolbar: "#1A1A1A", input: "#2A2A2A", row: "#222222",
    textMid: "#AAA", veryMuted: "#666",
  };
  const thStyle = {
    fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase",
    color: col.muted, padding: "8px 14px", textAlign: "left",
    userSelect: "none", whiteSpace: "nowrap", fontWeight: 500,
  };
  const tdStyle = {
    fontFamily: FONT, fontSize: 12, color: col.text,
    verticalAlign: "middle",
  };
  const inputStyle = {
    fontFamily: FONT, fontSize: 12, color: col.text,
    background: col.input, border: `1px solid ${col.accent}`,
    padding: "6px 8px", outline: "none", width: "100%", boxSizing: "border-box",
    borderRadius: RADIUS.md,
  };

  // ── Fetch rows from SKU DB ─────────────────────────────────────────────────
  const fetchRows = React.useCallback(async () => {
    setError(null); setRows(null);
    try {
      const pages = await queryAll(DB.skus);
      if (!pages.length) { setRows([]); setSchema({ titleKey: null, skuKey: null }); setNumCols([]); return; }

      const props0 = pages[0].properties || {};
      let titleKey = null, skuKey = null, typeKey = null;
      const numberKeys = new Set();

      // Detect all field types across all pages
      for (const page of pages) {
        for (const [k, v] of Object.entries(page.properties || {})) {
          if (v.type === "title")  titleKey = titleKey || k;
          if (v.type === "number") numberKeys.add(k);
          if (v.type === "rich_text" && (k.toLowerCase().includes("sku") || k.toLowerCase().includes("code") || k.toLowerCase().includes("product")) && !skuKey)
            skuKey = k;
          if ((v.type === "select" || v.type === "rich_text") && k.toLowerCase().includes("type") && !typeKey)
            typeKey = k;
        }
      }
      // Fallback typeKey: first select field
      if (!typeKey) {
        for (const [k, v] of Object.entries(props0)) {
          if (v.type === "select") { typeKey = k; break; }
        }
      }
      // Fallback skuKey: first rich_text
      if (!skuKey) {
        for (const [k, v] of Object.entries(props0)) {
          if (v.type === "rich_text") { skuKey = k; break; }
        }
      }

      // Pull select options from DB schema
      try {
        const dbSchema = await fetch(`${WORKER_URL}/database/${DB.skus}`).then(r => r.json());
        if (typeKey && dbSchema?.properties?.[typeKey]?.type === "select") {
          setSelectOptions((dbSchema.properties[typeKey].select?.options || []).map(o => o.name));
        }
      } catch(_) {}

      const sortedNumCols = [...numberKeys].sort();
      setNumCols(sortedNumCols);
      setSchema({ titleKey, skuKey, typeKey });

      // Detect a Notion "Last edited time" property — add one in Notion and it's auto-picked up.
      // This makes the Updated column a real DB field visible in Notion views, not just page metadata.
      let lastEditedKey = null;
      for (const [k, v] of Object.entries(pages[0]?.properties || {})) {
        if (v.type === "last_edited_time") { lastEditedKey = k; break; }
      }

      const parsed = pages.map(page => {
        const p = page.properties || {};
        const fileTag = titleKey ? (p[titleKey]?.title?.[0]?.plain_text || "") : "";
        const productCode = skuKey ? (p[skuKey]?.rich_text?.[0]?.plain_text || "") : "";
        const type = typeKey ? (p[typeKey]?.select?.name || p[typeKey]?.rich_text?.[0]?.plain_text || "") : "";
        const nums = {};
        for (const k of sortedNumCols) {
          nums[k] = p[k]?.number ?? null;
        }
        // Prefer the Notion DB property over page metadata so it matches what Notion shows
        const lastEdited = lastEditedKey
          ? (p[lastEditedKey]?.last_edited_time || page.last_edited_time)
          : page.last_edited_time;
        return { pageId: page.id, fileTag, productCode, type, nums, lastEdited };
      });
      setRows(parsed);
    } catch(e) { setError(e.message); setRows([]); }
  }, []);

  React.useEffect(() => { fetchRows(); }, [fetchRows, skuVersion]);

  // ── Run PO analysis — called on first tab visit or Refresh ─────────────
  // Listen for drawer-triggered analysis load
  React.useEffect(() => {
    const handler = () => {
      if (analysisData === null && !analysisLoading) {
        setAnalysisLoading(true); setAnalysisError(null);
        fetchPOAnalysis().then(d => setAnalysisData(d)).catch(e => setAnalysisError(e.message)).finally(() => setAnalysisLoading(false));
      }
    };
    window.addEventListener("wasabi-analysis-load", handler);
    return () => window.removeEventListener("wasabi-analysis-load", handler);
  }, [analysisData, analysisLoading]);

  const runAnalysis = () => {
    if (analysisLoading) return; // prevent double-fire
    setAnalysisLoading(true);
    setAnalysisError(null);
    fetchPOAnalysis()
      .then(d => setAnalysisData(d))
      .catch(e => setAnalysisError(e.message))
      .finally(() => setAnalysisLoading(false));
  };

  // ── Patch a single field ───────────────────────────────────────────────────
  const patchPage = async (pageId, properties) => {
    setSaving(s => ({ ...s, [pageId]: true }));
    try {
      await fetch(`${WORKER_URL}/page/${pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties }),
      });
    } finally { setSaving(s => ({ ...s, [pageId]: false })); }
  };

  const commitEdit = async (pageId, field, value) => {
    setEditCell(null);
    const row = rows.find(r => r.pageId === pageId);
    if (!row || !schema) return;

    if (field === "productCode" && schema.skuKey) {
      setRows(rs => rs.map(r => r.pageId === pageId ? { ...r, productCode: value } : r));
      await patchPage(pageId, { [schema.skuKey]: { rich_text: [{ text: { content: value } }] } });
    } else if (field === "fileTag" && schema.titleKey) {
      setRows(rs => rs.map(r => r.pageId === pageId ? { ...r, fileTag: value } : r));
      await patchPage(pageId, { [schema.titleKey]: { title: [{ text: { content: value } }] } });
    } else if (field === "type" && schema.typeKey) {
      setRows(rs => rs.map(r => r.pageId === pageId ? { ...r, type: value } : r));
      const prop = schema.typeKey;
      // Determine if it's a select or rich_text property
      const isSelect = selectOptions.length > 0;
      await patchPage(pageId, { [prop]: isSelect ? { select: value ? { name: value } : null } : { rich_text: [{ text: { content: value } }] } });
    } else if (numCols.includes(field)) {
      const num = value === "" ? null : Number(value);
      setRows(rs => rs.map(r => r.pageId === pageId ? { ...r, nums: { ...r.nums, [field]: num } } : r));
      await patchPage(pageId, { [field]: { number: num } });
    }
  };

  // ── Add new SKU entry ────────────────────────────────────────────────────
  const handleAdd = async () => {
    if (!addForm.fileTag.trim()) { setAddError("File Tag is required."); return; }
    setAddSaving(true); setAddError(null);
    try {
      const properties = {};
      if (schema?.titleKey) properties[schema.titleKey] = { title: [{ text: { content: addForm.fileTag.trim() } }] };
      if (schema?.skuKey && addForm.productCode.trim()) properties[schema.skuKey] = { rich_text: [{ text: { content: addForm.productCode.trim() } }] };
      if (schema?.typeKey && addForm.type.trim()) {
        properties[schema.typeKey] = selectOptions.length > 0
          ? { select: { name: addForm.type.trim() } }
          : { rich_text: [{ text: { content: addForm.type.trim() } }] };
      }
      const res = await fetch(`${WORKER_URL}/page`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ parent: { database_id: DB.skus }, properties }),
      });
      const data = await res.json();
      if (data.id) {
        const nums = {};
        for (const k of numCols) nums[k] = null;
        setRows(r => [...(r || []), { pageId: data.id, productCode: addForm.productCode.trim(), fileTag: addForm.fileTag.trim(), type: addForm.type.trim(), nums }]);
        setAddForm({ productCode: "", fileTag: "", type: "" });
        setShowAdd(false);
        onMutate();
      } else {
        setAddError(JSON.stringify(data).slice(0, 120));
      }
    } catch(e) { setAddError(e.message); }
    setAddSaving(false);
  };

  // ── Sort + filter ──────────────────────────────────────────────────────────
  const sortedRows = React.useMemo(() => {
    if (!rows) return [];
    const q = search.trim().toLowerCase();
    let filtered = rows.filter(r => {
      const matchSearch = !q
        || r.productCode.toLowerCase().includes(q)
        || r.fileTag.toLowerCase().includes(q)
        || r.type.toLowerCase().includes(q)
        || numCols.some(k => r.nums[k] !== null && String(r.nums[k]).includes(q));
      const matchType = !filterType || r.type === filterType;
      return matchSearch && matchType;
    });
    filtered.sort((a, b) => {
      let av, bv;
      if (sortCol === "productCode")    { av = a.productCode;     bv = b.productCode; }
      else if (sortCol === "fileTag")  { av = a.fileTag;  bv = b.fileTag; }
      else if (sortCol === "type")     { av = a.type;     bv = b.type; }
      else if (sortCol === "lastEdited") { av = a.lastEdited || ""; bv = b.lastEdited || ""; }
      else { av = a.nums[sortCol] ?? -Infinity; bv = b.nums[sortCol] ?? -Infinity; }
      if (typeof av === "number") return sortDir === "asc" ? av - bv : bv - av;
      return sortDir === "asc" ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
    });
    return filtered;
  }, [rows, search, sortDir, sortCol, numCols, filterType]);

  const toggleSort = (col) => {
    if (sortCol === col) setSortDir(d => d === "asc" ? "desc" : "asc");
    else { setSortCol(col); setSortDir("asc"); }
  };
  const sortIcon = (col) => sortCol === col ? (sortDir === "asc" ? " ↑" : " ↓") : "";

  // ── Editable cell component ────────────────────────────────────────────────
  const EditableCell = ({ pageId, field, value, width, numeric }) => {
    const active = editCell?.pageId === pageId && editCell.field === field;
    const display = numeric ? (value === null ? "—" : value.toLocaleString()) : (value || "—");
    return (
      <div
        style={{ ...tdStyle, flex: width ? `1 0 ${width}px` : "1 0 100px", padding: "0 16px", cursor: active ? "default" : "pointer", position: "relative", textAlign: numeric ? "right" : "left" }}
        onClick={() => { if (!active) setEditCell({ pageId, field, value: value !== null ? String(value) : "" }); }}
      >
        {active ? (
          <input
            autoFocus
            value={editCell.value}
            onChange={e => setEditCell(c => ({ ...c, value: e.target.value }))}
            onBlur={() => commitEdit(pageId, field, editCell.value)}
            onKeyDown={e => { if (e.key === "Enter") commitEdit(pageId, field, editCell.value); if (e.key === "Escape") setEditCell(null); }}
            style={{ ...inputStyle, width: "100%", minWidth: 0, textAlign: numeric ? "right" : "left" }}
          />
        ) : (
          <span style={{ display: "flex", alignItems: "center", gap: 6, color: (value !== null && value !== "") ? col.text : col.muted, justifyContent: numeric ? "flex-end" : "flex-start" }}>
            {display}
            <svg style={{ opacity: 0, transition: "opacity 0.12s", flexShrink: 0 }} className="inv-edit-icon"
              width="10" height="10" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
              <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
            </svg>
          </span>
        )}
      </div>
    );
  };

  const totalCols = 3 + numCols.length + 2; // productCode + fileTag + type + nums + updated + actions

  return (
    <div style={{ flex: 1, background: col.bg, display: "flex", flexDirection: "column", overflow: "hidden" }}>


      {/* ── Inventory tab ── */}
      {invTab === "inventory" && (<>

        {/* Action toolbar — matches Design Manager */}
        <div style={{ padding: isMobile ? "10px 12px 8px" : "12px 32px 10px", borderBottom: `1px solid ${col.border}`, display: "flex", justifyContent: "flex-end", gap: 10, background: col.toolbar }}>
          <button onClick={fetchRows} style={{ background: "transparent", border: `1px solid ${col.border}`, padding: "7px 16px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: col.textMid, cursor: "pointer", borderRadius: RADIUS.md }}>
            Refresh
          </button>
          <button onClick={() => { setShowAdd(true); setAddError(null); }} style={{ background: col.accent, border: "none", padding: "7px 18px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: "#fff", cursor: "pointer", borderRadius: RADIUS.md }}>
            + Add Item
          </button>
        </div>

        {/* Add Item modal */}
        {showAdd && (
          <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center" }}
            onClick={e => { if (e.target === e.currentTarget) setShowAdd(false); }}>
            <div style={{ background: col.card, border: `1px solid ${col.border}`, borderRadius: RADIUS.xl, padding: isMobile ? 24 : 32, width: isMobile ? "92vw" : "auto", minWidth: isMobile ? "auto" : 360, maxWidth: 440 }}>
              <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase", color: col.textMid, marginBottom: 20 }}>New SKU Entry</div>
              {[
                { label: "Product Code", key: "productCode", placeholder: "e.g. PROD-001" },
                { label: "File Tag", key: "fileTag", placeholder: "e.g. DSP-1905" },
              ].map(({ label, key, placeholder }) => (
                <div key={key} style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginBottom: 6 }}>{label}</div>
                  <input
                    value={addForm[key]}
                    onChange={e => setAddForm(f => ({ ...f, [key]: e.target.value }))}
                    placeholder={placeholder}
                    style={{ fontFamily: mono, fontSize: 12, color: col.text, background: col.input, border: `1px solid ${col.accent}`, padding: "8px 10px", outline: "none", width: "100%", boxSizing: "border-box", display: "block", borderRadius: RADIUS.md }}
                  />
                </div>
              ))}
              <div style={{ marginBottom: 16 }}>
                <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginBottom: 6 }}>Type</div>
                {selectOptions.length > 0 ? (
                  <select value={addForm.type} onChange={e => setAddForm(f => ({ ...f, type: e.target.value }))}
                    style={{ fontFamily: mono, fontSize: 12, color: col.text, background: col.input, border: `1px solid ${col.border}`, padding: "8px 10px", outline: "none", width: "100%", cursor: "pointer", appearance: "auto", borderRadius: RADIUS.md }}>
                    <option value="">— select —</option>
                    {selectOptions.map(opt => <option key={opt} value={opt}>{opt}</option>)}
                  </select>
                ) : (
                  <input value={addForm.type} onChange={e => setAddForm(f => ({ ...f, type: e.target.value }))}
                    placeholder="e.g. Apparel"
                    style={{ fontFamily: mono, fontSize: 12, color: col.text, background: col.input, border: `1px solid ${col.accent}`, padding: "8px 10px", outline: "none", width: "100%", boxSizing: "border-box", display: "block", borderRadius: RADIUS.md }} />
                )}
              </div>
              {addError && <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, marginBottom: 12 }}>{addError}</div>}
              <div style={{ display: "flex", gap: 10, marginTop: 8 }}>
                <button onClick={handleAdd} disabled={addSaving} style={{ background: col.accent, border: "none", padding: "10px 22px", fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: "#fff", cursor: addSaving ? "default" : "pointer", opacity: addSaving ? 0.6 : 1, borderRadius: RADIUS.md }}>
                  {addSaving ? "Saving…" : "Create"}
                </button>
                <button onClick={() => setShowAdd(false)} style={{ background: "none", border: `1px solid ${col.border}`, padding: "10px 18px", fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: col.muted, cursor: "pointer", borderRadius: RADIUS.md }}>
                  Cancel
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Search + filter toolbar */}
        <div style={{ padding: isMobile ? "10px 12px" : "12px 32px", borderBottom: `1px solid ${col.border}`, display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", background: col.toolbar }}>
          {/* Search input */}
          <div style={{ position: "relative", flex: isMobile ? "1" : "0 0 240px" }}>
            <svg style={{ position: "absolute", left: 9, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }}
              width="12" height="12" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
            </svg>
            <input
              value={search}
              onChange={e => setSearch(e.target.value)}
              placeholder="Search SKU codes, file tags, types…"
              style={{ fontFamily: mono, fontSize: 11, color: col.text, background: col.input, border: `1px solid ${col.border}`, padding: "6px 8px 6px 28px", outline: "none", width: "100%", boxSizing: "border-box", letterSpacing: "0.04em", borderRadius: RADIUS.md }}
            />
            {search && (
              <button onClick={() => setSearch("")} style={{ position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", color: col.textMid, fontFamily: mono, fontSize: 14, lineHeight: 1, padding: 0 }}>×</button>
            )}
          </div>
          {/* Type filter pills */}
          <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
            <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginRight: 2 }}>Type:</span>
            <button onClick={() => setFilterType(null)} style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase", padding: "5px 12px", cursor: "pointer", background: !filterType ? col.accent : "transparent", color: !filterType ? "#fff" : col.muted, border: `1px solid ${!filterType ? col.accent : col.border}`, transition: "all 0.12s" }}>All</button>
            {selectOptions.map(t => (
              <button key={t} onClick={() => setFilterType(filterType === t ? null : t)} style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase", padding: "5px 12px", cursor: "pointer", background: filterType === t ? col.accent : "transparent", color: filterType === t ? "#fff" : col.muted, border: `1px solid ${filterType === t ? col.accent : col.border}`, transition: "all 0.12s" }}>{t}</button>
            ))}
            {selectOptions.length === 0 && rows !== null && (
              <span style={{ fontFamily: mono, fontSize: 11, color: col.muted, fontStyle: "italic" }}>no types yet</span>
            )}
          </div>
        </div>

        {/* Table */}
        <div style={{ flex: 1, overflowY: "auto", overflowX: "auto", padding: isMobile ? "12px 8px" : "24px 32px" }}>
          {rows === null && (
            <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", color: col.muted, textTransform: "uppercase", padding: "40px 0", textAlign: "center" }}>Loading…</div>
          )}
          {error && (
            <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, padding: "20px 0" }}>Error: {error}</div>
          )}
          {rows !== null && !error && (<>
            {/* Column headers */}
            <div style={{ overflowX: "auto" }}>
            {!isMobile && <div style={{ display: "flex", padding: "0 16px", marginBottom: 6, minWidth: 700 }}>
              <span style={{ ...thStyle, flex: "1 0 140px", cursor: "pointer" }} onClick={() => toggleSort("productCode")}>Product Code{sortIcon("productCode")}</span>
              <span style={{ ...thStyle, flex: "1 0 160px", cursor: "pointer" }} onClick={() => toggleSort("fileTag")}>File Tag{sortIcon("fileTag")}</span>
              <span style={{ ...thStyle, flex: "1 0 140px", cursor: "pointer" }} onClick={() => toggleSort("type")}>Type{sortIcon("type")}</span>
              {numCols.map(k => <span key={k} style={{ ...thStyle, flex: "1 0 100px", textAlign: "right", cursor: "pointer" }} onClick={() => toggleSort(k)}>{k}{sortIcon(k)}</span>)}
              <span style={{ ...thStyle, flex: "0 0 90px", cursor: "pointer" }} onClick={() => toggleSort("lastEdited")}>Updated{sortIcon("lastEdited")}</span>
              <span style={{ ...thStyle, flex: "0 0 36px" }}/>
            </div>}
            {sortedRows.length === 0 && <div style={{ fontFamily: FONT, fontSize: 12, color: col.muted, textAlign: "center", padding: "40px 0" }}>{search ? "No results" : "No SKUs found"}</div>}
            {sortedRows.map((row, idx) => (
              <div key={row.pageId}
                style={{
                  display: "flex", alignItems: "center", minWidth: isMobile ? 0 : 700,
                  background: col.row, border: `1px solid ${col.border}`,
                  borderRadius: RADIUS.lg, padding: isMobile ? "10px 12px" : "8px 16px",
                  marginBottom: 5, boxShadow: "0 1px 3px rgba(0,0,0,0.2)",
                  transition: "transform 0.15s ease, box-shadow 0.15s ease, border-color 0.15s ease",
                  animation: `rowReveal 0.15s ease ${idx * 0.015}s both`,
                  flexWrap: isMobile ? "wrap" : "nowrap", gap: isMobile ? 6 : 0,
                }}
                onMouseEnter={e => { e.currentTarget.style.transform = "translateY(-1px)"; e.currentTarget.style.boxShadow = "0 4px 12px rgba(0,0,0,0.3)"; e.currentTarget.style.borderColor = col.border2; e.currentTarget.querySelectorAll(".inv-edit-icon").forEach(el => el.style.opacity = "1"); }}
                onMouseLeave={e => { e.currentTarget.style.transform = ""; e.currentTarget.style.boxShadow = "0 1px 3px rgba(0,0,0,0.2)"; e.currentTarget.style.borderColor = col.border; e.currentTarget.querySelectorAll(".inv-edit-icon").forEach(el => el.style.opacity = "0"); }}>
                <EditableCell pageId={row.pageId} field="productCode" value={row.productCode} width={140} />
                <EditableCell pageId={row.pageId} field="fileTag" value={row.fileTag} width={160} />
                {/* Type — dropdown if select options exist */}
                <div style={{ ...tdStyle, flex: "1 0 140px", padding: "0 16px", cursor: "pointer", position: "relative" }}
                  onClick={() => { if (!(editCell?.pageId === row.pageId && editCell.field === "type")) setEditCell({ pageId: row.pageId, field: "type", value: row.type || "" }); }}>
                  {editCell?.pageId === row.pageId && editCell.field === "type" ? (
                    selectOptions.length > 0 ? (
                      <select autoFocus value={editCell.value}
                        onChange={e => commitEdit(row.pageId, "type", e.target.value)}
                        onBlur={() => setEditCell(null)}
                        onKeyDown={e => { if (e.key === "Escape") setEditCell(null); }}
                        style={{ fontFamily: FONT, fontSize: 11, color: col.text, background: col.input, border: `1px solid ${col.accent}`, padding: "4px 6px", outline: "none", width: "100%", cursor: "pointer", appearance: "auto", borderRadius: RADIUS.sm }}>
                        <option value="">— none —</option>
                        {selectOptions.map(opt => <option key={opt} value={opt}>{opt}</option>)}
                      </select>
                    ) : (
                      <input autoFocus value={editCell.value}
                        onChange={e => setEditCell(c => ({ ...c, value: e.target.value }))}
                        onBlur={() => commitEdit(row.pageId, "type", editCell.value)}
                        onKeyDown={e => { if (e.key === "Enter") commitEdit(row.pageId, "type", editCell.value); if (e.key === "Escape") setEditCell(null); }}
                        style={{ ...inputStyle, width: "100%", minWidth: 0 }} />
                    )
                  ) : (
                    <span style={{ display: "flex", alignItems: "center", gap: 6, color: row.type ? col.text : col.muted }}>
                      {row.type || "—"}
                      <svg style={{ opacity: 0, transition: "opacity 0.12s", flexShrink: 0 }} className="inv-edit-icon"
                        width="10" height="10" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M7 10l5 5 5-5"/>
                      </svg>
                    </span>
                  )}
                </div>
                {numCols.map(k => (
                  <EditableCell key={k} pageId={row.pageId} field={k} value={row.nums[k]} numeric />
                ))}
                <div style={{ ...tdStyle, flex: "0 0 90px", padding: "0 8px", color: col.muted, fontSize: 11 }}>
                  {formatUpdated(row.lastEdited)}
                </div>
                <div style={{ ...tdStyle, flex: "0 0 36px", color: col.muted, fontFamily: FONT, fontSize: 12, textAlign: "center" }}>
                  {saving[row.pageId] ? "…" : ""}
                </div>
              </div>
            ))}
            </div>
          </>)}
        </div>
      </>)}

      {/* ── Analysis tab ── */}
      {invTab === "analysis" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden" }}>
          {/* Action toolbar */}
          <div style={{ padding: isMobile ? "10px 12px 8px" : "12px 32px 10px", borderBottom: `1px solid ${col.border}`, display: "flex", justifyContent: "flex-end", gap: 10, flexShrink: 0, background: col.toolbar }}>
            <button
              onClick={() => { setAnalysisData(null); runAnalysis(); }}
              disabled={analysisLoading}
              style={{ background: "none", border: `1px solid ${col.border}`, padding: "7px 16px", fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: analysisLoading ? col.veryMuted : col.textMid, cursor: analysisLoading ? "default" : "pointer", borderRadius: RADIUS.md }}>
              {analysisLoading ? "Loading…" : "Refresh"}
            </button>
          </div>
          {/* Content */}
          <div style={{ flex: 1, overflowY: "auto", padding: isMobile ? "16px 12px" : "24px 32px" }}>
            {analysisLoading && (
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "80px 0", gap: 20 }}>
                <svg width="48" height="48" viewBox="0 0 48 48" fill="none" xmlns="http://www.w3.org/2000/svg">
                  <style>{`
                    @keyframes po-spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
                    @keyframes po-pulse { 0%,100% { opacity:1; transform:scale(1); } 50% { opacity:0.6; transform:scale(0.85); } }
                    .po-ring { transform-origin: 24px 24px; animation: po-spin 1.4s linear infinite; }
                    .po-diamond { transform-origin: 24px 24px; animation: po-pulse 1.4s ease-in-out infinite; }
                  `}</style>
                  {/* Spinning arc */}
                  <circle className="po-ring" cx="24" cy="24" r="20" stroke={C.accent} strokeWidth="2" strokeLinecap="round"
                    strokeDasharray="94" strokeDashoffset="30" fill="none" opacity="0.25" />
                  <circle className="po-ring" cx="24" cy="24" r="20" stroke={C.accent} strokeWidth="2.5" strokeLinecap="round"
                    strokeDasharray="28" strokeDashoffset="0" fill="none"
                    style={{ animationDuration: "1.1s" }} />
                  {/* Centre diamond */}
                  <polygon className="po-diamond" points="24,16 30,24 24,32 18,24" fill={C.accent} opacity="0.9" />
                </svg>
                <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: C.accent, opacity: 0.7 }}>Analysing POs…</span>
              </div>
            )}
            {analysisError && !analysisLoading && (
              <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, padding: "20px 0" }}>Error: {analysisError}</div>
            )}
            {analysisData && !analysisLoading && (
              <POAnalysisReport report={analysisData} />
            )}
          </div>
        </div>
      )}

    </div>
  );
}

function DesignManager({ skuVersion = 0, onMutate = () => {}, designTab, setDesignTab }) {
  const [rows, setRows]           = React.useState(null);  // null = loading
  const [schema, setSchema]       = React.useState(null);  // {titleKey, filesKey, typeKey}
  const [error, setError]         = React.useState(null);
  const [saving, setSaving]       = React.useState({});    // {pageId: bool}
  const [editCell, setEditCell]   = React.useState(null);  // {pageId, field, value}
  const [showAdd, setShowAdd]     = React.useState(false);
  const [addForm, setAddForm]     = React.useState({ fileTag: "", designFiles: "", type: "", productCode: "" });
  const [addSaving, setAddSaving] = React.useState(false);
  const [addError, setAddError]   = React.useState(null);
  const [sortDir, setSortDir]       = React.useState("asc");
  const [search, setSearch]         = React.useState("");
  const [filterType, setFilterType] = React.useState(null);    // null = all
  const [selectOptions, setSelectOptions] = React.useState([]); // Notion select options for Type
  // designTab / setDesignTab received as props from App

  // ── Monday.com Design Projects state ──────────────────────────────────────────
  const [mondayRows, setMondayRows]                     = React.useState(null);   // null=loading
  const [mondayError, setMondayError]                   = React.useState(null);
  const [mondaySearch, setMondaySearch]                 = React.useState("");
  const [mondayBoardFilter, setMondayBoardFilter]       = React.useState(null);   // null=all
  const [mondayStatusFilter, setMondayStatusFilter]     = React.useState(null);
  const [mondayPriorityFilter, setMondayPriorityFilter] = React.useState(null);
  const [mondaySortCol, setMondaySortCol]               = React.useState("name");
  const [mondaySortDir, setMondaySortDir]               = React.useState("asc");
  const [mondayViewMode, setMondayViewMode]             = React.useState("projects"); // projects|intake|all
  const mondayLastFetch = React.useRef(0);
  const mondayHasLoaded = React.useRef(false); // tracks if we've ever loaded data

  const fetchMondayProjects = React.useCallback(async (force) => {
    // Debounce: ignore if fetched within last 5 seconds (unless forced)
    if (!force && Date.now() - mondayLastFetch.current < 5000) return;
    mondayLastFetch.current = Date.now();
    setMondayError(null);
    // Only show loading spinner on first fetch — don't blank out existing data on poll
    if (!mondayHasLoaded.current) setMondayRows(null);
    try {
      const query = `{
        boards(ids: [${MONDAY_ALL_IDS.join(",")}]) {
          id name
          columns { id title type }
          items_page(limit: 500) {
            items { id name group { id title } updated_at column_values { id type text value } }
          }
        }
      }`;
      const res = await fetch(`${WORKER_URL}/monday`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ query }),
      });
      const data = await res.json();
      if (data.error || data.errors) throw new Error(JSON.stringify(data.error || data.errors).slice(0, 200));
      const normalized = normalizeMondayData(data.data?.boards || []);
      setMondayRows(normalized);
      mondayHasLoaded.current = true;
    } catch (e) {
      setMondayError(e.message);
      if (!mondayHasLoaded.current) setMondayRows([]); // show empty state only if never loaded
    }
  }, []);

  // Fetch when Design Projects tab opens
  React.useEffect(() => {
    if (designTab === "design-projects") fetchMondayProjects(true);
  }, [designTab]);

  // 5-minute background poll while on Design Projects tab
  React.useEffect(() => {
    if (designTab !== "design-projects") return;
    const id = setInterval(() => fetchMondayProjects(false), 5 * 60 * 1000);
    return () => clearInterval(id);
  }, [designTab]);

  // ── Monday.com computed sorted/filtered rows ──────────────────────────────────
  const mondaySorted = React.useMemo(() => {
    if (!mondayRows) return [];
    let f = mondayRows;
    if (mondayViewMode === "projects") f = f.filter(r => !r.isIntake);
    if (mondayViewMode === "intake")   f = f.filter(r => r.isIntake);
    if (mondayBoardFilter) f = f.filter(r => r.board === mondayBoardFilter);
    if (mondayStatusFilter) f = f.filter(r => (r.projectStatus || r.approvalStatus || "").toLowerCase() === mondayStatusFilter.toLowerCase());
    if (mondayPriorityFilter) f = f.filter(r => (r.priority || "").toLowerCase().includes(mondayPriorityFilter.toLowerCase()));
    const q = mondaySearch.trim().toLowerCase();
    if (q) f = f.filter(r =>
      r.name.toLowerCase().includes(q) || r.board.toLowerCase().includes(q) ||
      (r.projectStatus || "").toLowerCase().includes(q) || (r.approvalStatus || "").toLowerCase().includes(q) ||
      (r.assignedPM || "").toLowerCase().includes(q) || (r.assignedDesign || "").toLowerCase().includes(q) ||
      (r.requestedBy || "").toLowerCase().includes(q) || (r.projectType || "").toLowerCase().includes(q) ||
      (r.description || "").toLowerCase().includes(q) || (r.group || "").toLowerCase().includes(q)
    );
    f = [...f].sort((a, b) => {
      const av = (a[mondaySortCol] || "").toLowerCase();
      const bv = (b[mondaySortCol] || "").toLowerCase();
      return av.localeCompare(bv);
    });
    return mondaySortDir === "desc" ? f.reverse() : f;
  }, [mondayRows, mondaySearch, mondayBoardFilter, mondayStatusFilter, mondayPriorityFilter, mondaySortCol, mondaySortDir, mondayViewMode]);

  const mondayBoards = React.useMemo(() => {
    if (!mondayRows) return [];
    return [...new Set(mondayRows.map(r => r.board))].sort();
  }, [mondayRows]);

  const mondayStatuses = React.useMemo(() => {
    if (!mondayRows) return [];
    return [...new Set(mondayRows.map(r => r.projectStatus || r.approvalStatus).filter(Boolean))].sort();
  }, [mondayRows]);

  const mondayPriorities = React.useMemo(() => {
    if (!mondayRows) return [];
    return [...new Set(mondayRows.filter(r => !r.isIntake).map(r => r.priority).filter(Boolean))].sort();
  }, [mondayRows]);

  // ── Fetch all rows from the SKUs DB ──────────────────────────────────────────
  const fetchRows = React.useCallback(async () => {
    setError(null);
    setRows(null);
    try {
      // Fetch database schema and pages in parallel
      const [dbSchema, pages] = await Promise.all([
        fetch(`${WORKER_URL}/database/${DB.skus}`).then(r => r.json()),
        queryAll(DB.skus),
      ]);

      if (!pages.length) { setRows([]); setSchema({ titleKey: null, filesKey: null, typeKey: null }); return; }

      // Introspect schema from first page
      const props = pages[0].properties || {};
      let titleKey = null, filesKey = null, typeKey = null, skuKey = null;
      for (const [k, v] of Object.entries(props)) {
        if (v.type === "title")  titleKey = k;
        if (v.type === "files" && filesKey === null) filesKey = k;
        if ((v.type === "select" || v.type === "rich_text") && k.toLowerCase().includes("type") && typeKey === null) typeKey = k;
        if ((v.type === "rich_text" || v.type === "title") && (k.toLowerCase().includes("sku") || k.toLowerCase().includes("code") || k.toLowerCase().includes("product")) && skuKey === null) skuKey = k;
      }
      // Fallback: first select field
      if (!typeKey) {
        for (const [k, v] of Object.entries(props)) {
          if (v.type === "select") { typeKey = k; break; }
        }
      }
      setSchema({ titleKey, filesKey, typeKey, skuKey });

      // Pull select options from database schema (the authoritative source)
      if (typeKey && dbSchema?.properties?.[typeKey]?.type === "select") {
        setSelectOptions((dbSchema.properties[typeKey].select?.options || []).map(o => o.name));
      }

      // Detect a Notion "Last edited time" property — add one in Notion and it's auto-picked up.
      let lastEditedKey = null;
      for (const [k, v] of Object.entries(pages[0]?.properties || {})) {
        if (v.type === "last_edited_time") { lastEditedKey = k; break; }
      }

      const parsed = pages.map(page => {
        const p = page.properties || {};
        const fileTag = titleKey ? (p[titleKey]?.title?.[0]?.plain_text || "") : "";
        const designFiles = filesKey ? (p[filesKey]?.files || []).map(f => ({
          name: f.name || "file",
          url: f.type === "external" ? f.external?.url : f.file?.url,
        })).filter(f => f.url) : [];
        const type = typeKey
          ? (p[typeKey]?.select?.name || p[typeKey]?.rich_text?.[0]?.plain_text || "")
          : "";
        const productCode = skuKey && skuKey !== titleKey
          ? (p[skuKey]?.rich_text?.[0]?.plain_text || "")
          : "";
        // Prefer the Notion DB property over page metadata so it matches what Notion shows
        const lastEdited = lastEditedKey
          ? (p[lastEditedKey]?.last_edited_time || page.last_edited_time)
          : page.last_edited_time;
        return { pageId: page.id, fileTag, designFiles, type, productCode, lastEdited };
      });
      setRows(parsed);
    } catch (e) {
      setError(e.message);
      setRows([]);
    }
  }, []);

  React.useEffect(() => { fetchRows(); }, [fetchRows, skuVersion]);

  // ── Patch a single field on a page ───────────────────────────────────────────
  const patchPage = async (pageId, properties) => {
    setSaving(s => ({ ...s, [pageId]: true }));
    try {
      await fetch(`${WORKER_URL}/page/${pageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties }),
      });
    } finally {
      setSaving(s => ({ ...s, [pageId]: false }));
    }
  };

  // ── Commit an inline edit ─────────────────────────────────────────────────────
  const commitEdit = async (pageId, field, value) => {
    const { titleKey, filesKey, typeKey, skuKey } = schema || {};
    setRows(r => r.map(row => row.pageId === pageId ? { ...row, [field]: value } : row));
    setEditCell(null);

    if (field === "fileTag" && titleKey) {
      await patchPage(pageId, { [titleKey]: { title: [{ text: { content: value } }] } });
    } else if (field === "type" && typeKey) {
      await patchPage(pageId, { [typeKey]: { select: { name: value } } });
    } else if (field === "productCode" && skuKey) {
      await patchPage(pageId, { [skuKey]: { rich_text: [{ text: { content: value } }] } });
    } else if (field === "designFiles" && filesKey) {
      const fileEntry = value.trim()
        ? [{ type: "external", name: value.trim().split("/").pop() || "file", external: { url: value.trim() } }]
        : [];
      // Optimistic update to row
      setRows(r => r.map(row => row.pageId === pageId
        ? { ...row, designFiles: fileEntry.map(f => ({ name: f.name, url: f.external.url })) }
        : row));
      await patchPage(pageId, { [filesKey]: { files: fileEntry } });
    }
    // Design files editing is handled separately via the add-file UI
  };

  // ── Add a new row ─────────────────────────────────────────────────────────────
  const handleAdd = async () => {
    if (!addForm.fileTag.trim()) { setAddError("File Tag is required."); return; }
    setAddSaving(true); setAddError(null);
    const { titleKey, filesKey, typeKey } = schema || {};
    try {
      const properties = {};
      if (titleKey) properties[titleKey] = { title: [{ text: { content: addForm.fileTag.trim() } }] };
      if (filesKey && addForm.designFiles.trim()) {
        properties[filesKey] = { files: [{ type: "external", name: addForm.fileTag.trim(), external: { url: addForm.designFiles.trim() } }] };
      }
      if (typeKey && addForm.type.trim()) {
        properties[typeKey] = { select: { name: addForm.type.trim() } };
      }
      if (skuKey && addForm.productCode.trim()) {
        properties[skuKey] = { rich_text: [{ text: { content: addForm.productCode.trim() } }] };
      }
      const res = await fetch(`${WORKER_URL}/page`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ parent: { database_id: DB.skus }, properties }),
      });
      const data = await res.json();
      if (data.id) {
        const newRow = {
          pageId: data.id,
          fileTag: addForm.fileTag.trim(),
          productCode: addForm.productCode.trim(),
          designFiles: addForm.designFiles.trim()
            ? [{ name: addForm.fileTag.trim(), url: addForm.designFiles.trim() }]
            : [],
          type: addForm.type.trim(),
        };
        setRows(r => [...(r || []), newRow]);
        setAddForm({ fileTag: "", designFiles: "", type: "", productCode: "" });
        setShowAdd(false);
        onMutate();
      } else {
        setAddError(JSON.stringify(data).slice(0, 120));
      }
    } catch(e) { setAddError(e.message); }
    setAddSaving(false);
  };

  const typeOptions = selectOptions; // always show all types defined in Notion, not just those currently in rows

  const sortedRows = React.useMemo(() => {
    if (!rows) return [];
    const q = search.trim().toLowerCase();
    let filtered = rows.filter(r => {
      const matchSearch = !q
        || r.fileTag.toLowerCase().includes(q)
        || r.type.toLowerCase().includes(q)
        || r.designFiles.some(f => f.name.toLowerCase().includes(q))
        || r.productCode.toLowerCase().includes(q);
      const matchType = !filterType || r.type === filterType;
      return matchSearch && matchType;
    });
    filtered.sort((a, b) => a.fileTag.localeCompare(b.fileTag));
    return sortDir === "asc" ? filtered : filtered.reverse();
  }, [rows, sortDir, search, filterType]);

  // ── Styles ────────────────────────────────────────────────────────────────────
  const mono = FONT;
  const { w: winW } = useWindowSize();
  const isMobile = winW < BP.mobile;
  const isTablet = winW < BP.tablet;
  const col = {
    bg: "#1E1E1E", surface: "#252525", border: "#333", border2: "#444",
    text: "#E8E8E8", muted: "#888", accent: C.accent, accentDim: C.accentDim,
    dark: C.dark, darkSurf: C.darkSurf, textMid: "#AAA",
    card: "#2D2D2D", cardBorder: "#363636", row: "#222222",
    input: "#2A2A2A", toolbar: "#1A1A1A", rowHover: "#2A2A2A",
  };

  const thStyle = {
    fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase",
    color: col.muted, padding: "8px 14px", textAlign: "left",
    userSelect: "none", fontWeight: 500,
  };
  const tdStyle = {
    fontFamily: FONT, fontSize: 12, color: col.text,
    verticalAlign: "middle",
  };
  const inputStyle = {
    fontFamily: FONT, fontSize: 12, color: col.text,
    background: col.input, border: `1px solid ${col.accent}`,
    padding: "4px 8px", outline: "none", width: "100%", boxSizing: "border-box",
    borderRadius: RADIUS.md,
  };

  return (
    <div style={{ flex: 1, background: col.bg, overflow: "hidden", display: "flex", flexDirection: "column" }}>


      {/* ── File Directory tab ── */}
      {designTab === "file-directory" && (<>

      {/* Action toolbar */}
      <div style={{ padding: isMobile ? "10px 12px 8px" : "12px 32px 10px", borderBottom: `1px solid ${col.border}`, display: "flex", justifyContent: "flex-end", gap: 10, background: col.toolbar }}>
        <button onClick={fetchRows} style={{ background: "transparent", border: `1px solid ${col.border}`, padding: "7px 16px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: col.muted, cursor: "pointer", borderRadius: RADIUS.md }}>
          Refresh
        </button>
        <button onClick={() => { setShowAdd(true); setAddError(null); }} style={{ background: col.accent, border: "none", padding: "7px 18px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: "#fff", cursor: "pointer", borderRadius: RADIUS.md }}>
          + Add Item
        </button>
      </div>

      {/* Search + filter toolbar */}
      <div style={{ padding: isMobile ? "10px 12px" : "12px 32px", borderBottom: `1px solid ${col.border}`, display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", background: col.toolbar }}>
        {/* Search input */}
        <div style={{ position: "relative", flex: isMobile ? "1" : "0 0 240px" }}>
          <svg style={{ position: "absolute", left: 9, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }}
            width="12" height="12" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
            <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
          </svg>
          <input
            value={search}
            onChange={e => setSearch(e.target.value)}
            placeholder="Search file tags, types…"
            style={{
              fontFamily: mono, fontSize: 11, color: col.text,
              background: col.input, border: `1px solid ${col.border}`,
              padding: "6px 8px 6px 28px", outline: "none", width: "100%",
              boxSizing: "border-box", letterSpacing: "0.04em",
              borderRadius: RADIUS.md,
            }}
          />
          {search && (
            <button onClick={() => setSearch("")} style={{
              position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)",
              background: "none", border: "none", cursor: "pointer", color: col.muted,
              fontFamily: mono, fontSize: 14, lineHeight: 1, padding: 0,
            }}>×</button>
          )}
        </div>

        {/* Type filter pills */}
        <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
          <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginRight: 2 }}>Type:</span>
          <button
            onClick={() => setFilterType(null)}
            style={{
              fontFamily: mono, fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase",
              padding: "5px 12px", cursor: "pointer", borderRadius: RADIUS.md,
              background: !filterType ? col.accent : "transparent",
              color: !filterType ? "#fff" : col.muted,
              border: `1px solid ${!filterType ? col.accent : col.border}`,
              transition: "all 0.12s",
            }}>All</button>
          {typeOptions.map(t => (
            <button key={t}
              onClick={() => setFilterType(filterType === t ? null : t)}
              style={{
                fontFamily: mono, fontSize: 11, letterSpacing: "0.1em", textTransform: "uppercase",
                padding: "5px 12px", cursor: "pointer", borderRadius: RADIUS.md,
                background: filterType === t ? col.accent : "transparent",
                color: filterType === t ? "#fff" : col.muted,
                border: `1px solid ${filterType === t ? col.accent : col.border}`,
                transition: "all 0.12s",
              }}>{t}</button>
          ))}
          {typeOptions.length === 0 && rows !== null && (
            <span style={{ fontFamily: mono, fontSize: 11, color: col.muted, fontStyle: "italic" }}>no types yet</span>
          )}
        </div>
      </div>

      {/* Add form modal */}
      {showAdd && (
        <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.6)", zIndex: 200, display: "flex", alignItems: "center", justifyContent: "center" }}
          onClick={e => { if (e.target === e.currentTarget) setShowAdd(false); }}>
          <div style={{ background: col.card, border: `1px solid ${col.cardBorder}`, padding: isMobile ? 24 : 32, width: isMobile ? "92vw" : "auto", minWidth: isMobile ? "auto" : 360, maxWidth: 440, borderRadius: RADIUS.xl }}>
            <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase", color: col.muted, marginBottom: 20 }}>New File Entry</div>

            {[
              { label: "File Tag", key: "fileTag", placeholder: "e.g. DSP-1905" },
              { label: "Product Code", key: "productCode", placeholder: "e.g. PROD-001" },
              { label: "Design Files (URL)", key: "designFiles", placeholder: "https://..." },
            ].map(({ label, key, placeholder }) => (
              <div key={key} style={{ marginBottom: 16 }}>
                <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginBottom: 6 }}>{label}</div>
                <input
                  value={addForm[key]}
                  onChange={e => setAddForm(f => ({ ...f, [key]: e.target.value }))}
                  placeholder={placeholder}
                  style={{ ...inputStyle, fontSize: 12, padding: "8px 10px", display: "block" }}
                />
              </div>
            ))}
            <div style={{ marginBottom: 16 }}>
              <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginBottom: 6 }}>Type</div>
              <select
                value={addForm.type}
                onChange={e => setAddForm(f => ({ ...f, type: e.target.value }))}
                style={{ fontFamily: mono, fontSize: 12, color: col.text, background: col.input, border: `1px solid ${col.border}`, padding: "8px 10px", outline: "none", width: "100%", cursor: "pointer", appearance: "auto", borderRadius: RADIUS.md }}
              >
                <option value="">— select —</option>
                {selectOptions.map(opt => <option key={opt} value={opt}>{opt}</option>)}
              </select>
            </div>

            {addError && <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, marginBottom: 12 }}>{addError}</div>}

            <div style={{ display: "flex", gap: 10, marginTop: 8 }}>
              <button onClick={handleAdd} disabled={addSaving} style={{ background: col.accent, border: "none", padding: "10px 22px", fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: "#fff", cursor: addSaving ? "default" : "pointer", opacity: addSaving ? 0.6 : 1, borderRadius: RADIUS.md }}>
                {addSaving ? "Saving…" : "Create"}
              </button>
              <button onClick={() => setShowAdd(false)} style={{ background: "none", border: `1px solid ${col.border}`, padding: "10px 18px", fontFamily: mono, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase", color: col.muted, cursor: "pointer", borderRadius: RADIUS.md }}>
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Table */}
      <div style={{ flex: 1, overflowY: "auto", overflowX: "auto", padding: isMobile ? "12px 8px" : "24px 32px" }}>
        {rows === null && (
          <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", color: col.muted, textTransform: "uppercase", padding: "40px 0", textAlign: "center" }}>
            Loading…
          </div>
        )}
        {error && (
          <div style={{ fontFamily: mono, fontSize: 11, color: col.accent, padding: "20px 0" }}>Error: {error}</div>
        )}
        {rows !== null && !error && (<>
          {/* Column headers */}
          <div style={{ overflowX: "auto" }}>
          {!isMobile && <div style={{ display: "flex", padding: "0 16px", marginBottom: 6, minWidth: 700 }}>
            <span style={{ ...thStyle, flex: "1 0 200px", cursor: "pointer" }} onClick={() => setSortDir(d => d === "asc" ? "desc" : "asc")}>File Tag {sortDir === "asc" ? "↑" : "↓"}</span>
            <span style={{ ...thStyle, flex: "0 0 140px" }}>Product Code</span>
            <span style={{ ...thStyle, flex: "2 0 160px" }}>Design Files</span>
            <span style={{ ...thStyle, flex: "0 0 160px" }}>Type</span>
            <span style={{ ...thStyle, flex: "0 0 90px" }}>Updated</span>
            <span style={{ ...thStyle, flex: "0 0 50px" }}/>
          </div>}
          {sortedRows.length === 0 && <div style={{ fontFamily: FONT, fontSize: 12, color: col.muted, textAlign: "center", padding: "40px 0" }}>No entries yet</div>}
          {sortedRows.map((row, idx) => {
            const isEditing = (field) => editCell?.pageId === row.pageId && editCell.field === field;
            const EditableCell = ({ field, value, width }) => {
              const active = isEditing(field);
              return (
                <div
                  style={{ ...tdStyle, flex: width ? `1 0 ${width}px` : "1 0 120px", padding: "0 16px", cursor: active ? "default" : "pointer", position: "relative" }}
                  onClick={() => { if (!active) setEditCell({ pageId: row.pageId, field, value: value || "" }); }}
                >
                  {active ? (
                    <input autoFocus value={editCell.value}
                      onChange={e => setEditCell(c => ({ ...c, value: e.target.value }))}
                      onBlur={() => commitEdit(row.pageId, field, editCell.value)}
                      onKeyDown={e => { if (e.key === "Enter") commitEdit(row.pageId, field, editCell.value); if (e.key === "Escape") setEditCell(null); }}
                      style={{ ...inputStyle, width: "100%", minWidth: 0 }} />
                  ) : (
                    <span style={{ display: "flex", alignItems: "center", gap: 6, color: value ? col.text : col.muted }}>
                      {value || "—"}
                      <svg style={{ opacity: 0, transition: "opacity 0.12s", flexShrink: 0 }} className="edit-icon"
                        width="10" height="10" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                        <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                      </svg>
                    </span>
                  )}
                </div>
              );
            };

            return (
              <div key={row.pageId}
                style={{
                  display: "flex", alignItems: "center", minWidth: isMobile ? 0 : 700,
                  background: col.row, border: `1px solid ${col.cardBorder}`,
                  borderRadius: RADIUS.lg, padding: isMobile ? "10px 12px" : "10px 16px",
                  marginBottom: 5, boxShadow: "0 1px 3px rgba(0,0,0,0.3)",
                  transition: "transform 0.15s ease, box-shadow 0.15s ease, background 0.15s ease",
                  animation: `slideLeft 0.18s ease ${idx * 0.025}s both`,
                  flexWrap: isMobile ? "wrap" : "nowrap", gap: isMobile ? 6 : 0,
                }}
                onMouseEnter={e => {
                  e.currentTarget.style.transform = "translateY(-1px)"; e.currentTarget.style.boxShadow = "0 4px 12px rgba(0,0,0,0.4)";
                  e.currentTarget.style.background = col.rowHover;
                  e.currentTarget.querySelectorAll(".edit-icon").forEach(el => el.style.opacity = "1");
                }}
                onMouseLeave={e => {
                  e.currentTarget.style.transform = ""; e.currentTarget.style.boxShadow = "0 1px 3px rgba(0,0,0,0.3)";
                  e.currentTarget.style.background = col.row;
                  e.currentTarget.querySelectorAll(".edit-icon").forEach(el => el.style.opacity = "0");
                }}>

                <EditableCell field="fileTag"  value={row.fileTag}  width={200} />
                <EditableCell field="productCode"  value={row.productCode}  width={140} />

                {/* Design Files — links + editable URL */}
                <div style={{ ...tdStyle, flex: "2 0 160px", padding: "0 16px", cursor: "pointer", position: "relative" }}
                  onClick={() => { if (!isEditing("designFiles")) setEditCell({ pageId: row.pageId, field: "designFiles", value: row.designFiles[0]?.url || "" }); }}>
                  {isEditing("designFiles") ? (
                    <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                      <input autoFocus value={editCell.value} placeholder="https://…"
                        onChange={e => setEditCell(c => ({ ...c, value: e.target.value }))}
                        onBlur={() => commitEdit(row.pageId, "designFiles", editCell.value)}
                        onKeyDown={e => { if (e.key === "Enter") commitEdit(row.pageId, "designFiles", editCell.value); if (e.key === "Escape") setEditCell(null); }}
                        style={{ ...inputStyle, width: "100%", minWidth: 0 }} />
                      <span style={{ fontFamily: FONT, fontSize: 10, color: col.muted }}>Enter to save · Esc to cancel</span>
                    </div>
                  ) : row.designFiles.length === 0 ? (
                    <span style={{ display: "flex", alignItems: "center", gap: 6, color: col.muted }}>
                      —
                      <svg style={{ opacity: 0, transition: "opacity 0.12s", flexShrink: 0 }} className="edit-icon"
                        width="10" height="10" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                        <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                      </svg>
                    </span>
                  ) : (
                    <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
                      {row.designFiles.map((f, fi) => (
                        <a key={fi} href={f.url} target="_blank" rel="noreferrer"
                          onClick={e => e.stopPropagation()}
                          style={{ color: col.accent, textDecoration: "none", fontSize: 10, fontFamily: FONT, display: "inline-flex", alignItems: "center", gap: 5 }}
                          onMouseEnter={e => e.currentTarget.style.textDecoration = "underline"}
                          onMouseLeave={e => e.currentTarget.style.textDecoration = "none"}>
                          <svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                            <path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/>
                            <path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>
                          </svg>
                          {f.name}
                        </a>
                      ))}
                      <span style={{ fontFamily: FONT, fontSize: 10, color: col.muted, marginTop: 2 }}>click row to edit URL</span>
                    </div>
                  )}
                </div>

                {/* Type — dropdown from Notion select options */}
                <div
                  style={{ ...tdStyle, flex: "0 0 160px", padding: "0 16px", cursor: "pointer", position: "relative" }}
                  onClick={() => { if (!isEditing("type")) setEditCell({ pageId: row.pageId, field: "type", value: row.type || "" }); }}>
                  {isEditing("type") ? (
                    <select autoFocus value={editCell.value}
                      onChange={e => commitEdit(row.pageId, "type", e.target.value)}
                      onBlur={() => setEditCell(null)}
                      onKeyDown={e => { if (e.key === "Escape") setEditCell(null); }}
                      style={{ fontFamily: FONT, fontSize: 11, color: col.text, background: col.input, border: `1px solid ${col.accent}`, padding: "4px 6px", outline: "none", width: "100%", cursor: "pointer", appearance: "auto", borderRadius: RADIUS.sm }}>
                      <option value="">— none —</option>
                      {selectOptions.map(opt => <option key={opt} value={opt}>{opt}</option>)}
                    </select>
                  ) : (
                    <span style={{ display: "flex", alignItems: "center", gap: 6, color: row.type ? col.text : col.muted }}>
                      {row.type || "—"}
                      <svg style={{ opacity: 0, transition: "opacity 0.12s", flexShrink: 0 }} className="edit-icon"
                        width="10" height="10" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                        <path d="M7 10l5 5 5-5"/>
                      </svg>
                    </span>
                  )}
                </div>

                {/* Updated */}
                <div style={{ ...tdStyle, flex: "0 0 90px", padding: "0 8px", color: col.muted, fontSize: 11 }}>
                  {formatUpdated(row.lastEdited)}
                </div>

                {/* Saving indicator */}
                <div style={{ ...tdStyle, textAlign: "center", flex: "0 0 50px" }}>
                  {saving[row.pageId] && (
                    <span style={{ fontFamily: FONT, fontSize: 10, color: col.muted }}>saving…</span>
                  )}
                </div>
              </div>
            );
          })}
          </div>
        </>)}
          {rows !== null && (
          <div style={{ fontFamily: mono, fontSize: 10, color: col.muted, letterSpacing: "0.12em", marginTop: 16, textTransform: "uppercase" }}>
            {sortedRows.length}{rows.length !== sortedRows.length ? ` of ${rows.length}` : ""} {sortedRows.length === 1 ? "entry" : "entries"}{rows.length !== sortedRows.length ? " (filtered)" : ""} · Click any cell to edit · Changes save to Notion instantly
          </div>
        )}
      </div>

      </>)}

      {/* ── Design Projects tab (Monday.com) ── */}
      {designTab === "design-projects" && (<>

      {/* Action toolbar */}
      <div style={{ padding: isMobile ? "10px 12px 8px" : "12px 32px 10px", borderBottom: `1px solid ${col.border}`, display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, background: col.toolbar, flexWrap: "wrap" }}>
        <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
          {["projects","intake","all"].map(m => (
            <button key={m} onClick={() => setMondayViewMode(m)} style={{
              fontFamily: FONT, fontSize: 11, letterSpacing: "0.06em", textTransform: "capitalize",
              padding: "5px 14px", cursor: "pointer", borderRadius: RADIUS.md,
              background: mondayViewMode === m ? col.accent : "transparent",
              color: mondayViewMode === m ? "#fff" : col.muted,
              border: `1px solid ${mondayViewMode === m ? col.accent : col.border}`,
              transition: "all 0.12s",
            }}>{m === "projects" ? "Projects" : m === "intake" ? "Intake" : "All"}</button>
          ))}
        </div>
        <div style={{ display: "flex", gap: 10 }}>
          {mondayRows !== null && <span style={{ fontFamily: FONT, fontSize: 11, color: col.muted, alignSelf: "center" }}>
            {mondaySorted.length} of {mondayRows.length} items
          </span>}
          <button onClick={() => fetchMondayProjects(true)} style={{ background: "transparent", border: `1px solid ${col.border}`, padding: "7px 16px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: col.muted, cursor: "pointer", borderRadius: RADIUS.md }}>
            ↻ Refresh
          </button>
        </div>
      </div>

      {/* Search + filter toolbar */}
      <div style={{ padding: isMobile ? "10px 12px" : "12px 32px", borderBottom: `1px solid ${col.border}`, display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", background: col.toolbar }}>
        {/* Search input */}
        <div style={{ position: "relative", flex: isMobile ? "1" : "0 0 260px" }}>
          <svg style={{ position: "absolute", left: 9, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }}
            width="12" height="12" viewBox="0 0 24 24" fill="none" stroke={col.muted} strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
            <circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>
          </svg>
          <input
            value={mondaySearch}
            onChange={e => setMondaySearch(e.target.value)}
            placeholder="Search projects, people, boards…"
            style={{
              fontFamily: FONT, fontSize: 11, color: col.text,
              background: col.input, border: `1px solid ${col.border}`,
              padding: "6px 8px 6px 28px", outline: "none", width: "100%",
              boxSizing: "border-box", letterSpacing: "0.04em",
              borderRadius: RADIUS.md,
            }}
          />
          {mondaySearch && (
            <button onClick={() => setMondaySearch("")} style={{
              position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)",
              background: "none", border: "none", cursor: "pointer", color: col.muted,
              fontFamily: FONT, fontSize: 14, lineHeight: 1, padding: 0,
            }}>×</button>
          )}
        </div>

        {/* Board filter pills */}
        {mondayBoards.length > 1 && (
          <div style={{ display: "flex", gap: 5, alignItems: "center", flexWrap: "wrap" }}>
            <span style={{ fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginRight: 2 }}>Board:</span>
            <button onClick={() => setMondayBoardFilter(null)} style={{
              fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
              background: !mondayBoardFilter ? col.accent : "transparent",
              color: !mondayBoardFilter ? "#fff" : col.muted,
              border: `1px solid ${!mondayBoardFilter ? col.accent : col.border}`, transition: "all 0.12s",
            }}>All</button>
            {mondayBoards.map(b => (
              <button key={b} onClick={() => setMondayBoardFilter(mondayBoardFilter === b ? null : b)} style={{
                fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
                background: mondayBoardFilter === b ? (BOARD_COLORS[b] || col.accent) : "transparent",
                color: mondayBoardFilter === b ? "#fff" : col.muted,
                border: `1px solid ${mondayBoardFilter === b ? (BOARD_COLORS[b] || col.accent) : col.border}`, transition: "all 0.12s",
              }}>{b}</button>
            ))}
          </div>
        )}

        {/* Status filter pills */}
        {mondayStatuses.length > 0 && (
          <div style={{ display: "flex", gap: 5, alignItems: "center", flexWrap: "wrap" }}>
            <span style={{ fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginRight: 2 }}>Status:</span>
            <button onClick={() => setMondayStatusFilter(null)} style={{
              fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
              background: !mondayStatusFilter ? col.accent : "transparent",
              color: !mondayStatusFilter ? "#fff" : col.muted,
              border: `1px solid ${!mondayStatusFilter ? col.accent : col.border}`, transition: "all 0.12s",
            }}>All</button>
            {mondayStatuses.map(s => {
              const sc = MONDAY_STATUS_COLORS[s] || col.muted;
              return (
                <button key={s} onClick={() => setMondayStatusFilter(mondayStatusFilter === s ? null : s)} style={{
                  fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
                  background: mondayStatusFilter === s ? sc : "transparent",
                  color: mondayStatusFilter === s ? "#fff" : sc,
                  border: `1px solid ${mondayStatusFilter === s ? sc : col.border}`, transition: "all 0.12s",
                }}>{s}</button>
              );
            })}
          </div>
        )}

        {/* Priority filter pills (only for projects view) */}
        {mondayViewMode !== "intake" && mondayPriorities.length > 0 && (
          <div style={{ display: "flex", gap: 5, alignItems: "center", flexWrap: "wrap" }}>
            <span style={{ fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: col.muted, marginRight: 2 }}>Priority:</span>
            <button onClick={() => setMondayPriorityFilter(null)} style={{
              fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
              background: !mondayPriorityFilter ? col.accent : "transparent",
              color: !mondayPriorityFilter ? "#fff" : col.muted,
              border: `1px solid ${!mondayPriorityFilter ? col.accent : col.border}`, transition: "all 0.12s",
            }}>All</button>
            {mondayPriorities.map(p => {
              const pc = MONDAY_PRIORITY_COLORS[p] || col.muted;
              return (
                <button key={p} onClick={() => setMondayPriorityFilter(mondayPriorityFilter === p ? null : p)} style={{
                  fontFamily: FONT, fontSize: 10, padding: "4px 10px", cursor: "pointer", borderRadius: RADIUS.md,
                  background: mondayPriorityFilter === p ? pc : "transparent",
                  color: mondayPriorityFilter === p ? "#fff" : pc,
                  border: `1px solid ${mondayPriorityFilter === p ? pc : col.border}`, transition: "all 0.12s",
                }}>{p}</button>
              );
            })}
          </div>
        )}
      </div>

      {/* Table area */}
      <div style={{ flex: 1, overflowY: "auto", overflowX: "auto", padding: isMobile ? "12px 8px" : "24px 32px" }}>

        {/* Loading spinner */}
        {mondayRows === null && (
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "80px 0", gap: 20 }}>
            <svg width="48" height="48" viewBox="0 0 48 48" fill="none">
              <style>{`@keyframes m-spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }`}</style>
              <circle style={{ transformOrigin: "24px 24px", animation: "m-spin 1.2s linear infinite" }}
                cx="24" cy="24" r="20" stroke={col.accent} strokeWidth="2.5" strokeLinecap="round"
                strokeDasharray="28" strokeDashoffset="0" fill="none" />
              <polygon points="24,16 30,24 24,32 18,24" fill={col.accent} opacity="0.9" />
            </svg>
            <span style={{ fontFamily: FONT, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: col.accent, opacity: 0.7 }}>Loading Monday.com…</span>
          </div>
        )}

        {/* Error */}
        {mondayError && (
          <div style={{ fontFamily: FONT, fontSize: 12, color: "#E2445C", padding: "16px 0" }}>
            Error: {mondayError}
          </div>
        )}

        {/* Empty state */}
        {mondayRows !== null && !mondayError && mondaySorted.length === 0 && (
          <div style={{ textAlign: "center", padding: "60px 0" }}>
            <div style={{ fontFamily: FONT, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: col.muted }}>
              {mondayRows.length === 0 ? "No items found on Monday.com" : "No matching items"}
            </div>
          </div>
        )}

        {/* Table */}
        {mondayRows !== null && mondaySorted.length > 0 && (<>
          {/* Column headers */}
          {!isMobile && (
            <div style={{ display: "flex", minWidth: 900, padding: "0 16px", marginBottom: 6 }}>
              {(mondayViewMode === "intake" ? [
                { label: "Board", field: "board", flex: "0 0 130px" },
                { label: "Name", field: "name", flex: "1 0 180px" },
                { label: "Group", field: "group", flex: "0 0 110px" },
                { label: "Type", field: "projectType", flex: "0 0 130px" },
                { label: "Requested By", field: "requestedBy", flex: "0 0 120px" },
                { label: "Approval", field: "approvalStatus", flex: "0 0 110px" },
                { label: "Deadline", field: "targetDeadline", flex: "0 0 100px" },
                { label: "Description", field: "description", flex: "1 0 160px" },
              ] : mondayViewMode === "all" ? [
                { label: "Board", field: "board", flex: "0 0 130px" },
                { label: "Name", field: "name", flex: "1 0 200px" },
                { label: "Group", field: "group", flex: "0 0 110px" },
                { label: "Status", field: "projectStatus", flex: "0 0 130px" },
                { label: "Assigned", field: "assignedPM", flex: "0 0 130px" },
                { label: "Date", field: "goLiveDate", flex: "0 0 100px" },
              ] : [
                { label: "Board", field: "board", flex: "0 0 130px" },
                { label: "Name", field: "name", flex: "1 0 180px" },
                { label: "Group", field: "group", flex: "0 0 110px" },
                { label: "Status", field: "projectStatus", flex: "0 0 120px" },
                { label: "Team", field: "involvedTeam", flex: "0 0 100px" },
                { label: "PM", field: "assignedPM", flex: "0 0 110px" },
                { label: "Design", field: "assignedDesign", flex: "0 0 110px" },
                { label: "Next Steps", field: "nextSteps", flex: "0 0 110px" },
                { label: "Priority", field: "priority", flex: "0 0 100px" },
                { label: "Go Live", field: "goLiveDate", flex: "0 0 95px" },
              ]).map(h => (
                <span key={h.field} onClick={() => {
                  if (mondaySortCol === h.field) setMondaySortDir(d => d === "asc" ? "desc" : "asc");
                  else { setMondaySortCol(h.field); setMondaySortDir("asc"); }
                }} style={{ ...thStyle, flex: h.flex, cursor: "pointer" }}>
                  {h.label} {mondaySortCol === h.field ? (mondaySortDir === "asc" ? "↑" : "↓") : ""}
                </span>
              ))}
            </div>
          )}

          {/* Rows */}
          {mondaySorted.map((row, idx) => {
            const statusVal = row.projectStatus || row.approvalStatus || "";
            const statusColor = MONDAY_STATUS_COLORS[statusVal] || col.muted;
            const prioColor = MONDAY_PRIORITY_COLORS[row.priority] || col.muted;
            const bColor = BOARD_COLORS[row.board] || "#6B7280";

            if (isMobile) {
              // Mobile: stacked card
              return (
                <div key={row.id} style={{
                  background: col.row, border: `1px solid ${col.cardBorder}`, borderRadius: RADIUS.lg,
                  padding: "12px 14px", marginBottom: 6, boxShadow: "0 1px 3px rgba(0,0,0,0.3)",
                }}>
                  <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 6 }}>
                    <span style={{ display: "inline-block", padding: "2px 8px", borderRadius: RADIUS.pill, fontSize: 9, fontFamily: FONT, fontWeight: 500, background: bColor, color: "#fff" }}>{row.board}</span>
                    {statusVal && <span style={{ display: "inline-block", padding: "2px 8px", borderRadius: RADIUS.pill, fontSize: 9, fontFamily: FONT, fontWeight: 500, background: statusColor + "22", color: statusColor }}>{statusVal}</span>}
                  </div>
                  <div style={{ fontFamily: FONT, fontSize: 13, fontWeight: 600, color: col.text, marginBottom: 4 }}>{row.name}</div>
                  {row.group && <div style={{ fontFamily: FONT, fontSize: 10, color: col.muted }}>{row.group}</div>}
                  <div style={{ display: "flex", gap: 12, marginTop: 6, flexWrap: "wrap" }}>
                    {row.assignedPM && <span style={{ fontFamily: FONT, fontSize: 10, color: col.textMid }}>PM: {row.assignedPM}</span>}
                    {row.assignedDesign && <span style={{ fontFamily: FONT, fontSize: 10, color: col.textMid }}>Design: {row.assignedDesign}</span>}
                    {row.requestedBy && <span style={{ fontFamily: FONT, fontSize: 10, color: col.textMid }}>By: {row.requestedBy}</span>}
                    {(row.goLiveDate || row.targetDeadline) && <span style={{ fontFamily: FONT, fontSize: 10, color: col.textMid }}>{row.goLiveDate || row.targetDeadline}</span>}
                  </div>
                </div>
              );
            }

            // Desktop: flex row
            const cols = mondayViewMode === "intake" ? [
              { val: <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: bColor, color: "#fff" }}>{row.board}</span>, flex: "0 0 130px" },
              { val: <span style={{ fontWeight: 600 }}>{row.name}</span>, flex: "1 0 180px" },
              { val: row.group, flex: "0 0 110px", color: col.textMid },
              { val: row.projectType, flex: "0 0 130px" },
              { val: row.requestedBy, flex: "0 0 120px", color: col.textMid },
              { val: statusVal ? <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: statusColor + "22", color: statusColor }}>{statusVal}</span> : "—", flex: "0 0 110px" },
              { val: row.targetDeadline || "—", flex: "0 0 100px", color: col.textMid },
              { val: (row.description || "").length > 80 ? row.description.slice(0, 80) + "…" : (row.description || "—"), flex: "1 0 160px", color: col.muted, fontSize: 11 },
            ] : mondayViewMode === "all" ? [
              { val: <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: bColor, color: "#fff" }}>{row.board}</span>, flex: "0 0 130px" },
              { val: <span style={{ fontWeight: 600 }}>{row.name}</span>, flex: "1 0 200px" },
              { val: row.group, flex: "0 0 110px", color: col.textMid },
              { val: statusVal ? <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: statusColor + "22", color: statusColor }}>{statusVal}</span> : "—", flex: "0 0 130px" },
              { val: row.assignedPM || row.requestedBy || "—", flex: "0 0 130px", color: col.textMid },
              { val: row.goLiveDate || row.targetDeadline || "—", flex: "0 0 100px", color: col.textMid },
            ] : [
              { val: <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: bColor, color: "#fff" }}>{row.board}</span>, flex: "0 0 130px" },
              { val: <span style={{ fontWeight: 600 }}>{row.name}</span>, flex: "1 0 180px" },
              { val: row.group, flex: "0 0 110px", color: col.textMid },
              { val: statusVal ? <span style={{ display: "inline-block", padding: "3px 10px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: statusColor + "22", color: statusColor }}>{statusVal}</span> : "—", flex: "0 0 120px" },
              { val: row.involvedTeam || "—", flex: "0 0 100px", color: col.textMid },
              { val: row.assignedPM || "—", flex: "0 0 110px", color: col.textMid },
              { val: row.assignedDesign || "—", flex: "0 0 110px", color: col.textMid },
              { val: row.nextSteps ? <span style={{ display: "inline-block", padding: "2px 8px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: (MONDAY_STATUS_COLORS[row.nextSteps] || col.muted) + "22", color: MONDAY_STATUS_COLORS[row.nextSteps] || col.muted }}>{row.nextSteps}</span> : "—", flex: "0 0 110px" },
              { val: row.priority ? <span style={{ display: "inline-block", padding: "2px 8px", borderRadius: RADIUS.pill, fontSize: 10, fontFamily: FONT, fontWeight: 500, background: prioColor + "22", color: prioColor }}>{row.priority}</span> : "—", flex: "0 0 100px" },
              { val: row.goLiveDate || "—", flex: "0 0 95px", color: col.textMid },
            ];

            return (
              <div key={row.id}
                style={{
                  display: "flex", alignItems: "center", minWidth: 900,
                  background: col.row, border: `1px solid ${col.cardBorder}`,
                  borderRadius: RADIUS.lg, padding: "10px 16px",
                  marginBottom: 5, boxShadow: "0 1px 3px rgba(0,0,0,0.3)",
                  transition: "transform 0.15s ease, box-shadow 0.15s ease, background 0.15s ease",
                  animation: `slideLeft 0.18s ease ${idx * 0.02}s both`,
                }}
                onMouseEnter={e => {
                  e.currentTarget.style.transform = "translateY(-1px)";
                  e.currentTarget.style.boxShadow = "0 4px 12px rgba(0,0,0,0.4)";
                  e.currentTarget.style.background = col.rowHover;
                }}
                onMouseLeave={e => {
                  e.currentTarget.style.transform = "";
                  e.currentTarget.style.boxShadow = "0 1px 3px rgba(0,0,0,0.3)";
                  e.currentTarget.style.background = col.row;
                }}
              >
                {cols.map((c, ci) => (
                  <div key={ci} style={{ ...tdStyle, flex: c.flex, padding: "0 10px", color: c.color || col.text, fontSize: c.fontSize || 12,
                    overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                    {c.val}
                  </div>
                ))}
              </div>
            );
          })}
        </>)}
      </div>
      </>)}

    </div>
  );
}

// ─── NOTIFICATIONS INBOX ─────────────────────────────────────────────────────

// Renders message text with proper formatting — paragraphs, bullets, section headers
function FormattedMessage({ text, mono, C, baseSize = 10 }) {
  if (!text) return null;
  const blocks = text.split(/\n\n+/);
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
      {blocks.map((block, bi) => {
        const lines = block.split("\n").filter(l => l.trim());
        if (!lines.length) return null;

        // Detect bullet section
        const bulletLines = lines.filter(l => /^\s*[•\-\*]/.test(l));
        if (bulletLines.length === lines.length) {
          return (
            <div key={bi} style={{ display: "flex", flexDirection: "column", gap: 3 }}>
              {lines.map((l, li) => (
                <div key={li} style={{ display: "flex", gap: 7, alignItems: "flex-start" }}>
                  <span style={{ color: C.accent, flexShrink: 0, lineHeight: 1.6, fontSize: baseSize }}>•</span>
                  <span style={{ fontFamily: mono, fontSize: baseSize, color: "#E8E8E8", lineHeight: 1.6 }}>
                    {l.replace(/^\s*[•\-\*]\s*/, "")}
                  </span>
                </div>
              ))}
            </div>
          );
        }

        // Mixed block — render line by line
        // startsWithStatusEmoji: checks code point directly to avoid emoji in regex char-class
        const startsWithStatusEmoji = (s) => {
          const cp = s.codePointAt(0);
          return cp === 0x1F534 || cp === 0x1F7E1 || cp === 0x26AA || cp === 0x1F4E6 ||
                 cp === 0x2705  || cp === 0x26A0  || cp === 0x1F6A8;
        };
        return (
          <div key={bi} style={{ display: "flex", flexDirection: "column", gap: 3 }}>
            {lines.map((l, li) => {
              const isBullet  = /^\s*[•\-\*]/.test(l);
              const isHeader  = startsWithStatusEmoji(l.trim()) || (!isBullet && l.trim().endsWith(":") && l.length < 55);
              if (isBullet) return (
                <div key={li} style={{ display: "flex", gap: 7, alignItems: "flex-start" }}>
                  <span style={{ color: C.accent, flexShrink: 0, lineHeight: 1.6, fontSize: baseSize }}>•</span>
                  <span style={{ fontFamily: mono, fontSize: baseSize, color: "#E8E8E8", lineHeight: 1.6 }}>
                    {l.replace(/^\s*[•\-\*]\s*/, "")}
                  </span>
                </div>
              );
              if (isHeader) return (
                <div key={li} style={{ fontFamily: mono, fontSize: baseSize - 1, fontWeight: 700, color: "#E8E8E8", letterSpacing: "0.03em", marginTop: li > 0 ? 2 : 0 }}>
                  {l}
                </div>
              );
              return (
                <div key={li} style={{ fontFamily: mono, fontSize: baseSize, color: "#E8E8E8", lineHeight: 1.65 }}>
                  {l}
                </div>
              );
            })}
          </div>
        );
      })}
    </div>
  );
}

// ─── ASSISTANT AGENT ─────────────────────────────────────────────────────────
// Log cache stored as type="log-entry" records in DB.notifications
// Inbox filters these out — they live only in the Log tab
async function fetchLogEntries() {
  try {
    const pages = await queryAll(DB.notifications, {
      property: "Type",
      select: { equals: "log-entry" },
    });
    return pages
      .filter(p => p.properties?.Status?.select?.name !== "permanently_deleted")
      .map(p => ({
        id:        p.id,
        text:      p.properties?.Message?.title?.[0]?.plain_text || "",
        timestamp: p.properties?.["Created At"]?.date?.start || p.created_time || new Date().toISOString(),
        status:    p.properties?.["Log Status"]?.select?.name || "pending",
        agentReply:p.properties?.["Agent Reply"]?.rich_text?.[0]?.plain_text || "",
      }))
      .sort((a, b) => a.timestamp > b.timestamp ? 1 : -1);
  } catch { return []; }
}

async function createLogEntry(text) {
  const now = new Date().toISOString();
  const res = await fetch(`${WORKER_URL}/page`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      parent: { database_id: DB.notifications },
      properties: {
        Message:      { title: [{ text: { content: text.slice(0, 2000) } }] },
        Type:         { select: { name: "log-entry" } },
        Status:       { select: { name: "read" } },
        "Log Status": { select: { name: "pending" } },
        "Created At": { date: { start: now } },
        Source:       { rich_text: [{ text: { content: "Log" } }] },
      },
    }),
  });
  const data = await res.json();
  return { id: data.id, text, timestamp: now, status: "pending", agentReply: "" };
}

async function updateLogEntry(id, fields) {
  const props = {};
  if (fields.text !== undefined)
    props.Message = { title: [{ text: { content: fields.text.slice(0, 2000) } }] };
  if (fields.status !== undefined)
    props["Log Status"] = { select: { name: fields.status } };
  if (fields.agentReply !== undefined)
    props["Agent Reply"] = { rich_text: [{ text: { content: fields.agentReply.slice(0, 2000) } }] };
  await fetch(`${WORKER_URL}/page/${id}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ properties: props }),
  });
}

async function deleteLogEntry(id) {
  await fetch(`${WORKER_URL}/page/${id}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ archived: true }),
  });
}

async function clearAllLogEntries(ids) {
  await Promise.all(ids.map(id => deleteLogEntry(id)));
}

function NotificationsInbox({ onClose, mono, C, onMount, notionOk, isThinking, inboxUnread: inboxUnreadProp }) {
  const { useState: us, useEffect: ue, useCallback: uc, useRef: ur } = React;

  // ── Tab ───────────────────────────────────────────────────────────────────
  const [tab, setTab] = us("log");

  // ── Log state ─────────────────────────────────────────────────────────────
  const [logEntries,  setLogEntries]  = us(null);
  const [logInput,    setLogInput]    = us("");
  const [editingId,   setEditingId]   = us(null);
  const [editText,    setEditText]    = us("");
  const [submitting,  setSubmitting]  = us(false);
  const [submitPhase, setSubmitPhase] = us("");
  const [globalFiles, setGlobalFiles] = us([]);
  const [entryFiles,  setEntryFiles]  = us({});
  const logEndRef      = ur(null);
  const logInputRef    = ur(null);
  const globalFileRef  = ur(null);
  const entryFileRef   = ur(null);
  const entryFileForId = ur(null);
  const logTextRef     = ur(null); // for auto-resize

  // ── Chat state ────────────────────────────────────────────────────────────
  const [chatMsgs,    setChatMsgs]    = us([]);
  const [chatInput,   setChatInput]   = us("");
  const [chatLoading, setChatLoading] = us(false);
  const [chatTool,    setChatTool]    = us(null);
  const chatAbortRef  = ur({ current: false });
  const chatAbortCtrl = ur({ current: null });
  const chatEndRef    = ur(null);
  const chatTextRef   = ur(null);

  // ── Gmail state ─────────────────────────────────────────────────────────
  const [gmailToken,    setGmailToken]    = us(null);
  const [gmailEmails,   setGmailEmails]   = us(null);   // null = not loaded
  const [gmailLoading,  setGmailLoading]  = us(false);
  const [gmailError,    setGmailError]    = us(null);
  const [gmailSelected, setGmailSelected] = us(new Set()); // Set of selected email ids
  const [gmailConnecting, setGmailConnecting] = us(false);

  // ── Inbox state ───────────────────────────────────────────────────────────
  const [notifications, setNotifications] = us(null);
  const [filter,        setFilter]        = us("unread");
  const [selected,      setSelected]      = us(null);
  const [emptyingTrash, setEmptyingTrash] = us(false);

  // ── Load ──────────────────────────────────────────────────────────────────
  const loadLog = uc(async () => {
    setLogEntries(null);
    const entries = await fetchLogEntries();
    setLogEntries(entries);
  }, []);

  const loadInbox = uc(async () => {
    try {
      const all = (await fetchNotifications({ includeDeleted: true }))
        .filter(n => n.type !== "log-entry");
      setNotifications(all);
    } catch { setNotifications([]); }
  }, []);

  ue(() => { loadLog(); loadInbox(); onMount?.(loadInbox); }, [loadLog, loadInbox]);
  ue(() => { logEndRef.current?.scrollIntoView({ behavior: "smooth" }); }, [logEntries]);
  ue(() => { chatEndRef.current?.scrollIntoView({ behavior: "smooth" }); }, [chatMsgs, chatLoading]);

  // Auto-resize textarea helpers
  const autoResize = (ref) => {
    if (!ref.current) return;
    ref.current.style.height = "auto";
    ref.current.style.height = Math.min(ref.current.scrollHeight, 140) + "px";
  };

  // ── Log helpers ───────────────────────────────────────────────────────────
  const addEntry = async () => {
    const text = logInput.trim();
    if (!text) return;
    setLogInput("");
    if (logTextRef.current) { logTextRef.current.style.height = "auto"; }
    const optimistic = { id: "tmp-" + Date.now(), text, timestamp: new Date().toISOString(), status: "pending", agentReply: "" };
    setLogEntries(prev => [...(prev || []), optimistic]);
    try {
      const real = await createLogEntry(text);
      setLogEntries(prev => prev.map(e => e.id === optimistic.id ? real : e));
      setEntryFiles(prev => {
        if (prev[optimistic.id]) {
          const c = { ...prev }; c[real.id] = c[optimistic.id]; delete c[optimistic.id]; return c;
        }
        return prev;
      });
    } catch { setLogEntries(prev => prev.filter(e => e.id !== optimistic.id)); }
    setTimeout(() => logTextRef.current?.focus(), 50);
  };

  const saveEdit = async (id) => {
    const text = editText.trim();
    if (!text) return;
    setLogEntries(prev => prev.map(e => e.id === id ? { ...e, text } : e));
    setEditingId(null);
    await updateLogEntry(id, { text });
  };

  const removeEntry = async (id) => {
    setLogEntries(prev => prev.filter(e => e.id !== id));
    setEntryFiles(prev => { const c = { ...prev }; delete c[id]; return c; });
    await deleteLogEntry(id);
  };

  const readFiles = (fileList) => Promise.all(Array.from(fileList).map(f =>
    new Promise(res => {
      const r = new FileReader();
      r.onload = () => res({ name: f.name, type: f.type, base64: r.result.split(",")[1] });
      r.readAsDataURL(f);
    })
  ));

  const onGlobalFiles = async (e) => {
    const files = await readFiles(e.target.files);
    setGlobalFiles(prev => [...prev, ...files]);
    e.target.value = "";
  };
  const onEntryFiles = async (e) => {
    const id = entryFileForId.current; if (!id) return;
    const files = await readFiles(e.target.files);
    setEntryFiles(prev => ({ ...prev, [id]: [...(prev[id] || []), ...files] }));
    e.target.value = ""; entryFileForId.current = null;
  };

  // ── Agent tools ───────────────────────────────────────────────────────────
  const AGENT_TOOLS = [
    { name: "query_database", description: `Query Notion databases. Available: projects=${DB.projects}, vendors=${DB.vendors}, skus=${DB.skus}, rules=${DB.rules}, changelog=${DB.changelog}, notifications=${DB.notifications}, agentConfig=${DB.agentConfig}.`, input_schema: { type: "object", properties: { database_id: { type: "string" }, filter: { type: "object" }, sorts: { type: "array" } }, required: ["database_id"] } },
    { name: "get_page", description: "Fetch a single Notion page by ID.", input_schema: { type: "object", properties: { page_id: { type: "string" } }, required: ["page_id"] } },
    { name: "create_page", description: "Create a new Notion page/record.", input_schema: { type: "object", properties: { database_id: { type: "string" }, properties: { type: "object" } }, required: ["database_id", "properties"] } },
    { name: "update_page", description: "Update a Notion page's properties.", input_schema: { type: "object", properties: { page_id: { type: "string" }, properties: { type: "object" } }, required: ["page_id", "properties"] } },
    { name: "post_notification", description: "Post a message to the inbox.", input_schema: { type: "object", properties: { message: { type: "string" }, type: { type: "string", enum: ["notification","summary","alert"] }, source: { type: "string" } }, required: ["message"] } },
  ];

  const buildSystem = () =>
    `You are the Assistant Agent for a hemp-derived THC edibles production company with full read/write access to all Notion production data.\n\n` +
    `Databases: projects=${DB.projects}, vendors=${DB.vendors}, skus=${DB.skus}, rules=${DB.rules}, changelog=${DB.changelog}, notifications=${DB.notifications}, agentConfig=${DB.agentConfig}\n\n` +
    `When processing a log batch: work through each item, query for context as needed, take the action, post a structured inbox summary (type:"summary", source:"Assistant Agent") on completion, and write one changelog entry.\n` +
    `Changelog format: "Assistant Agent ran — {summary}. {HH:MM AM/PM}"\n\nBe direct and practical.`;

  // ── Submit log batch ──────────────────────────────────────────────────────
  const submitLog = async () => {
    const pending = (logEntries || []).filter(e => e.status === "pending");
    if (!pending.length || submitting) return;
    setSubmitting(true); setSubmitPhase("thinking");
    setLogEntries(prev => prev.map(e => e.status === "pending" ? { ...e, status: "processing" } : e));
    const entryList = pending.map((e, i) => {
      const files = entryFiles[e.id] || [];
      return `${i + 1}. ${e.text}${files.length ? ` [${files.map(f => f.name).join(", ")}]` : ""}`;
    }).join("\n");
    const contentParts = [{ type: "text", text: `Process this log batch:\n\n${entryList}` }];
    globalFiles.forEach(f => { if (f.type.startsWith("image/")) contentParts.push({ type: "image", source: { type: "base64", media_type: f.type, data: f.base64 } }); });
    try {
      const abort = { current: false };
      const { text } = await runAgent([{ role: "user", content: contentParts }], t => setSubmitPhase("working — " + t), abort, { current: null }, buildSystem(), { model: "claude-sonnet-4-20250514", maxTokens: 4000, tools: AGENT_TOOLS, callWorkerFn: callWorker });
      await Promise.all(pending.map(e => updateLogEntry(e.id, { status: "actioned", agentReply: text.slice(0, 400) })));
      const time = new Date().toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" });
      await writeChangelog("Assistant Agent", `processed ${pending.length} log item${pending.length !== 1 ? "s" : ""} — ${pending.length} actioned. ${time}`);
      await clearAllLogEntries(pending.map(e => e.id));
      setLogEntries(prev => prev.filter(e => !pending.find(p => p.id === e.id)));
      setGlobalFiles([]); setEntryFiles(prev => { const c = {...prev}; pending.forEach(e => delete c[e.id]); return c; });
      setSubmitPhase("done");
      setTimeout(() => { loadInbox(); setSubmitPhase(""); }, 2000);
    } catch(e) {
      setSubmitPhase("");
      setLogEntries(prev => prev.map(e => e.status === "processing" ? { ...e, status: "pending" } : e));
    }
    setSubmitting(false);
  };

  // ── Chat send ─────────────────────────────────────────────────────────────
  const sendChat = async () => {
    const text = chatInput.trim();
    if (!text || chatLoading) return;
    setChatInput(""); if (chatTextRef.current) chatTextRef.current.style.height = "auto";
    const next = [...chatMsgs, { role: "user", content: text }];
    setChatMsgs(next); setChatLoading(true); setChatTool(null);
    chatAbortRef.current = { current: false };
    try {
      const { text: reply } = await runAgent(next, t => setChatTool(t), chatAbortRef.current, chatAbortCtrl, buildSystem(), { model: "claude-haiku-4-5-20251001", maxTokens: 2000, tools: AGENT_TOOLS.slice(0, 4), callWorkerFn: callWorker });
      setChatMsgs(prev => [...prev, { role: "assistant", content: reply }]);
    } catch(e) { if (e.message !== "ABORTED") setChatMsgs(prev => [...prev, { role: "assistant", content: "Error: " + e.message }]); }
    setChatLoading(false); setChatTool(null);
  };

  // ── Gmail helpers ─────────────────────────────────────────────────────────
  const connectGmail = async () => {
    if (!GCAL_CLIENT_ID) { setGmailError("GCAL_CLIENT_ID is not set. Paste your Google OAuth Client ID into the constant at the top of ProductionPM.jsx."); return; }
    setGmailConnecting(true); setGmailError(null);
    try {
      await loadGIS();
      const resp = await requestGmailToken(GCAL_CLIENT_ID);
      if (!resp) throw new Error("Auth cancelled or failed");
      setGmailToken(resp.access_token);
      await loadGmail(resp.access_token);
    } catch(e) { setGmailError(e.message); }
    setGmailConnecting(false);
  };

  const loadGmail = async (token) => {
    const tok = token || gmailToken;
    if (!tok) return;
    setGmailLoading(true); setGmailError(null);
    try {
      const emails = await fetchGmailMessages(tok, 30);
      setGmailEmails(emails);
    } catch(e) { setGmailError(e.message); }
    setGmailLoading(false);
  };

  // Auto-load when tab switched to gmail and already connected
  ue(() => {
    if (tab === "gmail" && gmailToken && gmailEmails === null) loadGmail();
  }, [tab, gmailToken]);

  const toggleGmailSelect = (id) => {
    setGmailSelected(prev => {
      const next = new Set(prev);
      next.has(id) ? next.delete(id) : next.add(id);
      return next;
    });
  };

  const briefMeOnEmails = () => {
    const emails = (gmailEmails || []).filter(e => gmailSelected.size === 0 || gmailSelected.has(e.id));
    if (!emails.length) return;
    const body = emails.map((e, i) =>
      `[${i+1}] From: ${e.from}\nSubject: ${e.subject}\nDate: ${e.date}\nPreview: ${e.snippet}`
    ).join("\n\n");
    const prompt = `Here are ${emails.length} recent email${emails.length !== 1 ? "s" : ""} from my inbox. Give me a concise brief — group by urgency/topic, flag anything that needs action, and summarize the rest in a few bullets.\n\n${body}`;
    setChatInput(prompt);
    setTab("chat");
    setTimeout(() => chatTextRef.current?.focus(), 80);
  };

  const fmtGmailDate = (dateStr) => {
    if (!dateStr) return "";
    const d = new Date(dateStr);
    if (isNaN(d)) return dateStr.slice(0, 10);
    const now = new Date(), diffH = (now - d) / 3600000;
    if (diffH < 1)  return `${Math.round(diffH * 60)}m`;
    if (diffH < 24) return `${Math.floor(diffH)}h`;
    if (diffH < 168) return d.toLocaleDateString([], { weekday: "short" });
    return d.toLocaleDateString([], { month: "short", day: "numeric" });
  };

  const parseFrom = (from) => {
    const m = from.match(/^"?([^"<]+)"?\s*<?[^>]*>?$/);
    return m ? m[1].trim() : from.split("@")[0];
  };

  // ── Inbox helpers ─────────────────────────────────────────────────────────
  const updateStatus = async (id, status) => {
    setNotifications(prev => prev?.map(n => n.id === id ? { ...n, status } : n));
    await updateNotifStatus(id, status);
  };
  const openNotif = (id) => {
    setSelected(id);
    const n = notifications?.find(n => n.id === id);
    if (n?.status === "unread") updateStatus(id, "read");
  };
  const handleEmptyTrash = async () => {
    const trashed = (notifications || []).filter(n => n.status === "deleted");
    if (!trashed.length) return;
    setEmptyingTrash(true);
    await Promise.all(trashed.map(n => permanentlyDeleteNotif(n.id)));
    setNotifications(prev => prev?.filter(n => n.status !== "deleted"));
    if (trashed.find(n => n.id === selected)) setSelected(null);
    setEmptyingTrash(false);
  };
  const filtered = (notifications || []).filter(n => {
    if (filter === "unread")   return n.status === "unread";
    if (filter === "read")     return n.status === "read";
    if (filter === "archived") return n.status === "archived";
    if (filter === "trash")    return n.status === "deleted";
    return n.status !== "deleted";
  });
  const selectedNotif = selected ? notifications?.find(n => n.id === selected) : null;
  const counts = (notifications || []).reduce((acc, n) => { acc[n.status] = (acc[n.status] || 0) + 1; return acc; }, {});
  const unreadCount = counts["unread"] || 0;
  const trashCount  = counts["deleted"] || 0;

  const fmtDate = (iso) => {
    if (!iso) return "";
    const d = new Date(iso), now = new Date(), diffH = (now - d) / 3600000;
    if (diffH < 1)  return `${Math.round(diffH * 60)}m ago`;
    if (diffH < 24) return `${Math.floor(diffH)}h ago`;
    return d.toLocaleDateString([], { month: "short", day: "numeric" });
  };
  const isStatusEmoji = (s) => { const cp = s.codePointAt?.(0); return [0x1F534,0x1F7E1,0x26AA,0x1F4E6,0x2705,0x26A0,0x1F6A8].includes(cp); };
  const previewText = (msg) => {
    if (!msg) return "";
    const line = msg.split("\n").find(l => { const t = l.trim(); return t && t.length > 3 && !isStatusEmoji(t); });
    return (line || msg).replace(/^[•\-\*]\s*/, "").slice(0, 78).trim();
  };

  const TYPE_COLORS = { alert: "#E05252", notification: C.accent, summary: C.green, email: "#4A7FC1" };
  const TYPE_ICON   = { alert: "⚠", notification: "◆", summary: "≡", email: "✉" };
  const INBOX_FILTERS = [
    { id: "unread", label: "Unread", badge: unreadCount },
    { id: "all",    label: "All",    badge: null },
    { id: "read",   label: "Read",   badge: null },
    { id: "archived", label: "Archived", badge: null },
    { id: "trash",  label: "Trash",  badge: trashCount || null },
  ];

  const pendingCount = (logEntries || []).filter(e => e.status === "pending").length;

  // ── Shared styles — Wasabi Dark Mode ──────────────────────────────────────
  const tabBtn = (active) => ({
    flex: 1, padding: "7px 4px", border: "none", cursor: "pointer",
    fontFamily: mono, fontSize: 10,
    background: active ? C.accent : "transparent",
    color: active ? "#fff" : "#888",
    borderRadius: 6, transition: "background 0.14s, color 0.14s",
  });

  const STATUS_COL = {
    pending:    { border: "1px solid #333",          bg: "#2A2A2A",             dot: C.accent },
    processing: { border: "1px solid rgba(255,180,0,0.3)",      bg: "rgba(255,180,0,0.06)",  dot: "#C8960A" },
    actioned:   { border: "1px solid #333",          bg: "#1A1A1A",                  dot: C.green },
    "needs clarification": { border: "1px solid rgba(224,82,82,0.3)", bg: "rgba(224,82,82,0.06)", dot: "#E05252" },
  };

  // Pill input wrap — Wasabi Dark Mode
  const pillWrap = {
    display: "flex", alignItems: "flex-end", gap: 10,
    background: "#1A1A1A", border: "none", borderRadius: 999,
    padding: "10px 16px", boxShadow: "0 4px 24px rgba(0,0,0,0.22)",
  };
  const pillTextarea = {
    flex: 1, background: "transparent", border: "none", outline: "none",
    color: "#E8E8E8", fontFamily: "'Outfit','DM Sans',sans-serif",
    fontSize: 13, lineHeight: 1.6, resize: "none",
    maxHeight: 140, minHeight: 24,
  };
  const sendCircle = (active) => ({
    width: 36, height: 36, border: "none", borderRadius: "50%",
    cursor: active ? "pointer" : "default",
    background: active ? C.accent : "#333",
    color: "#fff", display: "flex", alignItems: "center", justifyContent: "center",
    flexShrink: 0, transition: "background 0.15s", outline: "none",
  });

  return (
    <div style={{
      width: 320, flexShrink: 0,
      background: "#1E1E1E",
      borderRight: `1px solid #333`,
      display: "flex", flexDirection: "column",
      transition: "width 0.25s cubic-bezier(0.4,0,0.2,1)",
      overflow: "hidden", minHeight: 0,
      fontFamily: "'Outfit','DM Sans',sans-serif",
    }}>

      {/* ── Header ── */}
      <div style={{
        padding: "14px 14px 0", flexShrink: 0,
        borderBottom: `1px solid #333`,
        background: "#1A1A1A",
      }}>
        {/* Character + label + close */}
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
          <InboxCharacter
            unreadCount={inboxUnreadProp || 0}
            isOpen={false}
            notionOk={notionOk}
            collapsed={false}
            onClick={onClose}
            isThinking={isThinking}
          />

          <button onClick={onClose} title="Close" style={{
            marginLeft: "auto", background: "none", border: "none",
            cursor: "pointer", color: "#888", padding: 4,
            display: "flex", alignItems: "center", justifyContent: "center",
          }}>
            <svg width="12" height="12" viewBox="0 0 12 12" fill="none">
              <line x1="1" y1="1" x2="11" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
              <line x1="11" y1="1" x2="1" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/>
            </svg>
          </button>
        </div>

        {/* Tab bar */}
        <div style={{ display: "flex", gap: 3, marginBottom: 12, background: "#222222", borderRadius: 8, padding: 3 }}>
          <button style={tabBtn(tab === "log")} onClick={() => setTab("log")}>
            Log{pendingCount > 0 ? ` (${pendingCount})` : ""}
          </button>
          <button style={tabBtn(tab === "chat")} onClick={() => setTab("chat")}>Chat</button>
          <button style={tabBtn(tab === "inbox")} onClick={() => setTab("inbox")}>
            Inbox{unreadCount > 0 ? ` (${unreadCount})` : ""}
          </button>
          <button style={tabBtn(tab === "gmail")} onClick={() => setTab("gmail")}>
            Gmail{gmailEmails ? ` (${gmailEmails.length})` : ""}
          </button>
        </div>
      </div>

      {/* ══════════════════════════ LOG TAB ══════════════════════════════ */}
      {tab === "log" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0, overflow: "hidden" }}>

          {/* Entry list */}
          <div style={{ flex: 1, overflowY: "auto", padding: "12px 12px 6px" }}>
            {logEntries === null && (
              <div style={{ textAlign: "center", color: "#888", fontSize: 10, marginTop: 32, letterSpacing: "0.12em", textTransform: "uppercase" }}>Loading…</div>
            )}
            {logEntries !== null && logEntries.length === 0 && !submitting && (
              <div style={{ textAlign: "center", color: "#888", fontSize: 10, marginTop: 40, lineHeight: 2, letterSpacing: "0.1em", textTransform: "uppercase" }}>
                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ color: "#888", marginBottom: 8 }}>
                  <rect x="8" y="2" width="8" height="4" rx="1"/>
                  <path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/>
                  <line x1="9" y1="12" x2="15" y2="12"/><line x1="9" y1="16" x2="13" y2="16"/>
                </svg>
                No entries yet<br/>
                <span style={{ fontSize: 9, opacity: 0.6 }}>Add notes or to-dos below</span>
              </div>
            )}

            {(logEntries || []).map((entry, idx) => {
              const sc = STATUS_COL[entry.status] || STATUS_COL.pending;
              const isEditing = editingId === entry.id;
              const files = entryFiles[entry.id] || [];
              return (
                <div key={entry.id} style={{
                  marginBottom: 8, borderRadius: 8, border: sc.border,
                  background: sc.bg, padding: "9px 10px",
                  opacity: entry.status === "actioned" ? 0.45 : 1,
                  transition: "opacity 0.3s",
                }}>
                  <div style={{ display: "flex", alignItems: "flex-start", gap: 7 }}>
                    {/* Index */}
                    <span style={{ fontSize: 8, color: "#666", flexShrink: 0, marginTop: 3, letterSpacing: "0.06em", fontFamily: mono }}>
                      {String(idx + 1).padStart(2, "0")}
                    </span>

                    <div style={{ flex: 1, minWidth: 0 }}>
                      {isEditing ? (
                        <textarea
                          autoFocus value={editText}
                          onChange={e => setEditText(e.target.value)}
                          onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); saveEdit(entry.id); } if (e.key === "Escape") setEditingId(null); }}
                          style={{ width: "100%", boxSizing: "border-box", background: "#2A2A2A", border: `1px solid ${C.accent}`, borderRadius: 4, fontFamily: "'Outfit',sans-serif", fontSize: 12, color: "#E8E8E8", resize: "none", minHeight: 52, padding: "4px 6px", outline: "none" }}
                        />
                      ) : (
                        <div style={{ fontSize: 12, color: "#E8E8E8", lineHeight: 1.55, whiteSpace: "pre-wrap", wordBreak: "break-word", fontFamily: "'Outfit','DM Sans',sans-serif" }}>
                          {entry.text}
                        </div>
                      )}

                      {entry.agentReply && !isEditing && (
                        <div style={{ marginTop: 6, paddingTop: 6, borderTop: "1px solid #333", fontSize: 10, color: C.accent, lineHeight: 1.5, fontFamily: mono, letterSpacing: "0.04em" }}>
                          <span style={{ opacity: 0.6 }}>◈ </span>{entry.agentReply}
                        </div>
                      )}

                      {files.length > 0 && (
                        <div style={{ display: "flex", flexWrap: "wrap", gap: 3, marginTop: 5 }}>
                          {files.map((f, fi) => (
                            <span key={fi} style={{ fontSize: 8, padding: "2px 6px", borderRadius: 999, background: `${C.accent}18`, color: C.accent, border: `1px solid ${C.accent}40`, display: "flex", alignItems: "center", gap: 3 }}>
                              <svg width="8" height="8" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" style={{marginRight:2}}><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>{f.name}
                              <span style={{ cursor: "pointer", color: C.orange, display:"flex", alignItems:"center" }} onClick={() => setEntryFiles(prev => ({ ...prev, [entry.id]: prev[entry.id].filter((_,i)=>i!==fi) }))}>
                                <svg width="8" height="8" viewBox="0 0 10 10" fill="none"><line x1="1" y1="1" x2="9" y2="9" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/><line x1="9" y1="1" x2="1" y2="9" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/></svg>
                              </span>
                            </span>
                          ))}
                        </div>
                      )}
                    </div>

                    {/* Action buttons */}
                    {entry.status === "pending" && !isEditing && (
                      <div style={{ display: "flex", gap: 2, flexShrink: 0 }}>
                        <button title="Attach" onClick={() => { entryFileForId.current = entry.id; entryFileRef.current?.click(); }}
                          style={{ background: "none", border: "none", cursor: "pointer", color: C.accent, padding: 2, display:"flex", alignItems:"center" }}>
                          <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>
                        </button>
                        <button title="Edit" onClick={() => { setEditingId(entry.id); setEditText(entry.text); }}
                          style={{ background: "none", border: "none", cursor: "pointer", color: C.accent, padding: 2, display:"flex", alignItems:"center" }}>
                          <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg>
                        </button>
                        <button title="Delete" onClick={() => removeEntry(entry.id)}
                          style={{ background: "none", border: "none", cursor: "pointer", color: C.orange, padding: 2, display:"flex", alignItems:"center" }}>
                          <svg width="12" height="12" viewBox="0 0 12 12" fill="none"><line x1="1" y1="1" x2="11" y2="11" stroke="currentColor" strokeWidth="2" strokeLinecap="round"/><line x1="11" y1="1" x2="1" y2="11" stroke="currentColor" strokeWidth="2" strokeLinecap="round"/></svg>
                        </button>
                      </div>
                    )}
                    {isEditing && (
                      <div style={{ display: "flex", gap: 3, flexShrink: 0 }}>
                        <button onClick={() => saveEdit(entry.id)} style={{ background: C.accent, border: "none", borderRadius: 4, cursor: "pointer", color: "#fff", fontSize: 9, padding: "3px 7px", letterSpacing: "0.08em", fontFamily: mono }}>Save</button>
                        <button onClick={() => setEditingId(null)} style={{ background: "none", border: "none", cursor: "pointer", color: "#888", padding: 2, display:"flex", alignItems:"center" }}>
                      <svg width="11" height="11" viewBox="0 0 12 12" fill="none"><line x1="1" y1="1" x2="11" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/><line x1="11" y1="1" x2="1" y2="11" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/></svg>
                    </button>
                      </div>
                    )}

                    {/* Status dot */}
                    <span style={{ width: 6, height: 6, borderRadius: "50%", background: sc.dot, flexShrink: 0, marginTop: 5 }} title={entry.status} />
                  </div>
                </div>
              );
            })}

            {/* Submit phase feedback */}
            {submitPhase && submitPhase !== "done" && (
              <div style={{ fontSize: 10, color: C.accent, letterSpacing: "0.12em", textTransform: "uppercase", padding: "6px 2px", display: "flex", alignItems: "center", gap: 7, fontFamily: mono }}>
                <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block" }}>◯</span>
                {submitPhase}
              </div>
            )}
            {submitPhase === "done" && (
              <div style={{ fontSize: 10, color: C.green, letterSpacing: "0.1em", padding: "6px 2px", fontFamily: mono }}>
                Batch complete — check Inbox
              </div>
            )}
            <div ref={logEndRef} />
          </div>

          {/* Global file chips */}
          {globalFiles.length > 0 && (
            <div style={{ padding: "0 12px 6px", flexShrink: 0 }}>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 3 }}>
                {globalFiles.map((f, i) => (
                  <span key={i} style={{ fontSize: 8, padding: "2px 7px", borderRadius: 999, background: "#222222", color: "#888", border: "1px solid #333", display: "flex", alignItems: "center", gap: 3 }}>
                    <svg width="8" height="8" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" style={{marginRight:2}}><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>{f.name}
                    <span style={{ cursor: "pointer", color: C.orange, display:"flex", alignItems:"center" }} onClick={() => setGlobalFiles(prev => prev.filter((_,j)=>j!==i))}>
                      <svg width="8" height="8" viewBox="0 0 10 10" fill="none"><line x1="1" y1="1" x2="9" y2="9" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/><line x1="9" y1="1" x2="1" y2="9" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round"/></svg>
                    </span>
                  </span>
                ))}
              </div>
            </div>
          )}

          {/* Log input — pill style */}
          <div style={{ padding: "10px 12px 14px", flexShrink: 0, borderTop: "1px solid #333" }}>
            <div style={pillWrap}>
              <button onClick={() => globalFileRef.current?.click()} title="Attach file"
                style={{ background: "none", border: "none", cursor: "pointer", color: C.accent, fontSize: 15, lineHeight: 1, padding: "0 2px", flexShrink: 0, alignSelf: "center" }}>
                <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>
              </button>
              <textarea
                ref={logTextRef}
                value={logInput}
                onChange={e => { setLogInput(e.target.value); autoResize(logTextRef); }}
                onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); addEntry(); } }}
                placeholder="Add a note or to-do…"
                disabled={submitting}
                rows={1}
                style={{ ...pillTextarea }}
              />
              <button onClick={addEntry} disabled={!logInput.trim() || submitting} style={sendCircle(!!logInput.trim() && !submitting)}>
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><line x1="12" y1="19" x2="12" y2="5"/><polyline points="5 12 12 5 19 12"/></svg>
              </button>
            </div>

            {/* Submit batch button */}
            <button onClick={submitLog} disabled={submitting || !pendingCount} style={{
              width: "100%", marginTop: 8, padding: "8px 0",
              background: (!submitting && pendingCount) ? C.accent : "#222222",
              color: (!submitting && pendingCount) ? "#fff" : "#888",
              border: "none", borderRadius: 8, cursor: (!submitting && pendingCount) ? "pointer" : "default",
              fontFamily: mono, fontSize: 10,
              transition: "background 0.15s",
            }}>
              {submitting ? "Working…" : `Submit for Review${pendingCount ? ` (${pendingCount})` : ""}`}
            </button>
          </div>

          <input ref={globalFileRef} type="file" multiple style={{ display: "none" }} onChange={onGlobalFiles} />
          <input ref={entryFileRef}  type="file" multiple style={{ display: "none" }} onChange={onEntryFiles} />
        </div>
      )}

      {/* ══════════════════════════ CHAT TAB ══════════════════════════════ */}
      {tab === "chat" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
          <div style={{ flex: 1, overflowY: "auto", padding: "12px 14px 8px" }}>
            {chatMsgs.length === 0 && (
              <div style={{ textAlign: "center", color: "#888", fontSize: 10, marginTop: 40, lineHeight: 2, letterSpacing: "0.1em", textTransform: "uppercase" }}>
                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ color: "#888", marginBottom: 8 }}>
                <path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>
              </svg>
                Ask anything or request<br/>direct Notion actions.
              </div>
            )}
            {chatMsgs.map((msg, i) => (
              <div key={i} style={{ marginBottom: 12, display: "flex", flexDirection: msg.role === "user" ? "row-reverse" : "row", gap: 7 }}>
                {msg.role === "assistant" && (
                  <div style={{ width: 24, height: 24, borderRadius: "50%", background: "#222222", border: "1px solid #333", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <span style={{ fontSize: 8, color: C.accent, fontFamily: mono }}>◈</span>
                  </div>
                )}
                <div style={{
                  maxWidth: "85%", padding: "8px 12px", borderRadius: 10,
                  background: msg.role === "user" ? "#2D2D2D" : "transparent",
                  border: msg.role === "user" ? "1px solid #363636" : "none",
                  color: msg.role === "user" ? "#E8E8E8" : "#E8E8E8",
                  fontSize: 12, lineHeight: 1.55,
                  fontFamily: "'Outfit','DM Sans',sans-serif",
                }}>
                  {msg.role === "assistant"
                    ? <FormattedMessage text={msg.content} mono={mono} C={{ text: "#E8E8E8", textMid: "#AAA", muted: "#888", surface: "#222222", accent: C.accent, border: "#333" }} baseSize={12} />
                    : msg.content}
                </div>
              </div>
            ))}
            {chatLoading && (
              <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                <div style={{ width: 24, height: 24, borderRadius: "50%", background: "#222222", border: "1px solid #333", display: "flex", alignItems: "center", justifyContent: "center" }}>
                  <span style={{ fontSize: 8, color: C.accent, fontFamily: mono }}>◈</span>
                </div>
                <div style={{ fontFamily: mono, fontSize: 10, color: C.accent, letterSpacing: "0.12em", textTransform: "uppercase", display: "flex", alignItems: "center", gap: 6 }}>
                  <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block" }}>◯</span>
                  {chatTool || "thinking"}
                </div>
              </div>
            )}
            <div ref={chatEndRef} />
          </div>

          <div style={{ padding: "10px 12px 14px", flexShrink: 0, borderTop: "1px solid #333" }}>
            <div style={pillWrap}>
              <textarea
                ref={chatTextRef}
                value={chatInput}
                onChange={e => { setChatInput(e.target.value); autoResize(chatTextRef); }}
                onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); sendChat(); } }}
                placeholder="Ask anything…"
                disabled={chatLoading}
                rows={1}
                style={{ ...pillTextarea }}
              />
              {chatLoading && (
                <button onClick={() => { chatAbortRef.current.current = true; chatAbortCtrl.current?.abort?.(); }}
                  style={{ background: "none", border: `1px solid #C04040`, borderRadius: 999, padding: "5px 10px", fontFamily: mono, fontSize: 9, color: "#C04040", cursor: "pointer", flexShrink: 0 }}>
                  <svg width="10" height="10" viewBox="0 0 10 10" fill="currentColor"><rect x="1" y="1" width="8" height="8" rx="1.5"/></svg>
                </button>
              )}
              <button onClick={sendChat} disabled={!chatInput.trim() || chatLoading} style={sendCircle(!!chatInput.trim() && !chatLoading)}>
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"><line x1="12" y1="19" x2="12" y2="5"/><polyline points="5 12 12 5 19 12"/></svg>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ══════════════════════════ INBOX TAB ═════════════════════════════ */}
      {tab === "inbox" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
          {/* Filter pills */}
          <div style={{ padding: "10px 12px 8px", flexShrink: 0, display: "flex", gap: 4, overflowX: "auto" }}>
            {INBOX_FILTERS.map(f => (
              <button key={f.id} onClick={() => { setFilter(f.id); setSelected(null); }} style={{
                background: filter === f.id ? C.accent : "#222222",
                color: filter === f.id ? "#fff" : "#888",
                border: `1px solid ${filter === f.id ? C.accent : "#333"}`,
                borderRadius: 999, padding: "4px 9px", cursor: "pointer",
                fontFamily: mono, fontSize: 9, letterSpacing: "0.1em", whiteSpace: "nowrap",
                transition: "background 0.12s",
              }}>
                {f.label}{f.badge ? ` (${f.badge})` : ""}
              </button>
            ))}
            {filter === "trash" && trashCount > 0 && (
              <button onClick={handleEmptyTrash} disabled={emptyingTrash} style={{ marginLeft: "auto", background: "none", border: `1px solid #E05252`, borderRadius: 999, padding: "4px 9px", cursor: "pointer", fontFamily: mono, fontSize: 9, color: "#E05252", letterSpacing: "0.1em" }}>
                {emptyingTrash ? "…" : "Empty"}
              </button>
            )}
          </div>

          {/* List */}
          <div style={{ flex: 1, overflowY: "auto" }}>
            {notifications === null && (
              <div style={{ padding: 20, textAlign: "center", color: "#888", fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase" }}>Loading…</div>
            )}
            {notifications !== null && filtered.length === 0 && (
              <div style={{ padding: 28, textAlign: "center", color: "#888", fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase" }}>No {filter} messages</div>
            )}
            {filtered.map(notif => (
              <div key={notif.id} onClick={() => openNotif(notif.id)} style={{
                padding: "10px 12px", borderBottom: "1px solid #2A2A2A",
                cursor: "pointer",
                background: selected === notif.id ? "#2D2D2D" : "transparent",
                transition: "background 0.1s",
              }}
                onMouseEnter={e => { if (selected !== notif.id) e.currentTarget.style.background = "#222222"; }}
                onMouseLeave={e => { if (selected !== notif.id) e.currentTarget.style.background = "transparent"; }}
              >
                <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 3 }}>
                  <span style={{ color: TYPE_COLORS[notif.type] || C.accent, fontSize: 9 }}>{TYPE_ICON[notif.type] || "◆"}</span>
                  <span style={{ fontSize: 9, color: "#888", letterSpacing: "0.06em", fontFamily: mono }}>{notif.source || "System"}</span>
                  <span style={{ marginLeft: "auto", fontSize: 8, color: "#666", fontFamily: mono }}>{fmtDate(notif.createdAt)}</span>
                  {notif.status === "unread" && <span style={{ width: 5, height: 5, borderRadius: "50%", background: C.accent, flexShrink: 0 }} />}
                </div>
                <div style={{ fontSize: 11, color: notif.status === "unread" ? "#E8E8E8" : "#AAA", lineHeight: 1.4, fontFamily: "'Outfit','DM Sans',sans-serif" }}>
                  {previewText(notif.message)}
                </div>
              </div>
            ))}
          </div>

          {/* Detail pane */}
          {selectedNotif && (
            <div style={{ borderTop: "1px solid #333", background: "#222222", maxHeight: "50%", overflowY: "auto", flexShrink: 0 }}>
              <div style={{ padding: "12px 12px 14px" }}>
                <div style={{ display: "flex", gap: 6, marginBottom: 10, flexWrap: "wrap", alignItems: "center" }}>
                  <button onClick={() => setSelected(null)} style={{ background: "none", border: "none", cursor: "pointer", color: "#888", padding: 2, display:"flex", alignItems:"center" }}>
                  <svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M9 2L4 7l5 5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round"/></svg>
                </button>
                  {["read","archived","deleted"].map(s => (
                    <button key={s} onClick={() => { updateStatus(selectedNotif.id, s); if (s==="deleted") setSelected(null); }}
                      style={{ background: selectedNotif.status===s ? C.accent : "#1A1A1A", color: selectedNotif.status===s ? "#fff" : "#888", border: "1px solid #333", borderRadius: 6, padding: "3px 8px", cursor: "pointer", fontFamily: mono, fontSize: 8 }}>
                      {s}
                    </button>
                  ))}
                </div>
                <div style={{ fontSize: 8, color: "#888", marginBottom: 8, letterSpacing: "0.06em", fontFamily: mono }}>
                  {selectedNotif.source && <span style={{ color: TYPE_COLORS[selectedNotif.type] || C.accent, marginRight: 8 }}>{TYPE_ICON[selectedNotif.type]} {selectedNotif.source}</span>}
                  {fmtDate(selectedNotif.createdAt)}
                </div>
                <FormattedMessage
                  text={selectedNotif.message} mono={mono}
                  C={{ text: "#E8E8E8", textMid: "#AAA", muted: "#888", surface: "#1A1A1A", accent: C.accent, border: "#333" }}
                  baseSize={11}
                />
              </div>
            </div>
          )}

          {/* Refresh */}
          <div style={{ padding: "8px 12px", flexShrink: 0, borderTop: "1px solid #333", display: "flex", justifyContent: "flex-end" }}>
            <button onClick={loadInbox} style={{ background: "none", border: "1px solid #333", borderRadius: 6, padding: "4px 10px", cursor: "pointer", fontFamily: mono, fontSize: 8, color: "#888", letterSpacing: "0.1em" }}>
            <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" style={{marginRight:4}}><polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/></svg>
            Refresh
          </button>
          </div>
        </div>
      )}

      {/* ══════════════════════════ GMAIL TAB ═════════════════════════════ */}
      {tab === "gmail" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>

          {/* Not connected */}
          {!gmailToken && (
            <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 16, padding: "0 24px" }}>
              <svg width="36" height="36" viewBox="0 0 24 24" fill="none" stroke="#888" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"/>
                <polyline points="22,6 12,13 2,6"/>
              </svg>
              <div style={{ fontFamily: "'Outfit','DM Sans',sans-serif", fontSize: 12, color: "#AAA", textAlign: "center", lineHeight: 1.6 }}>
                Read-only Gmail access.<br/>Fetch and brief on recent emails.
              </div>
              {gmailError && (
                <div style={{ fontFamily: mono, fontSize: 10, color: "#E05252", textAlign: "center", maxWidth: 240, lineHeight: 1.5 }}>{gmailError}</div>
              )}
              <button onClick={connectGmail} disabled={gmailConnecting} style={{
                background: C.accent, border: "none", borderRadius: 999,
                padding: "9px 22px", fontFamily: "'Outfit','DM Sans',sans-serif",
                fontSize: 12, fontWeight: 600, color: "#fff",
                cursor: gmailConnecting ? "default" : "pointer",
                opacity: gmailConnecting ? 0.7 : 1, outline: "none",
                display: "flex", alignItems: "center", gap: 8,
              }}>
                {gmailConnecting ? (
                  <><span style={{ animation: "spin 1s linear infinite", display: "inline-block" }}>◯</span> Connecting…</>
                ) : (
                  <><svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round"><path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"/><polyline points="22,6 12,13 2,6"/></svg> Connect Gmail</>
                )}
              </button>
            </div>
          )}

          {/* Loading */}
          {gmailToken && gmailLoading && (
            <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", gap: 10 }}>
              <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block", color: C.accent, fontSize: 18 }}>◯</span>
              <span style={{ fontFamily: mono, fontSize: 10, color: "#888", letterSpacing: "0.12em", textTransform: "uppercase" }}>Loading inbox…</span>
            </div>
          )}

          {/* Error after connect */}
          {gmailToken && !gmailLoading && gmailError && (
            <div style={{ padding: "20px 16px", fontFamily: mono, fontSize: 11, color: "#E05252" }}>{gmailError}</div>
          )}

          {/* Email list */}
          {gmailToken && !gmailLoading && gmailEmails && (
            <>
              {/* Toolbar */}
              <div style={{ padding: "8px 12px", borderBottom: "1px solid #333", flexShrink: 0, display: "flex", alignItems: "center", gap: 8 }}>
                <span style={{ fontFamily: mono, fontSize: 9, color: "#888", letterSpacing: "0.1em", textTransform: "uppercase", flex: 1 }}>
                  {gmailSelected.size > 0 ? `${gmailSelected.size} selected` : `${gmailEmails.length} messages`}
                </span>
                {gmailSelected.size > 0 && (
                  <button onClick={() => setGmailSelected(new Set())} style={{ background: "none", border: "none", cursor: "pointer", fontFamily: mono, fontSize: 9, color: "#888", letterSpacing: "0.08em" }}>
                    Clear
                  </button>
                )}
                <button onClick={() => loadGmail()} style={{ background: "none", border: "1px solid #333", borderRadius: 6, padding: "3px 8px", cursor: "pointer", fontFamily: mono, fontSize: 9, color: "#888", letterSpacing: "0.08em", display: "flex", alignItems: "center", gap: 4 }}>
                  <svg width="9" height="9" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"><polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/></svg>
                </button>
                <button onClick={briefMeOnEmails} style={{
                  background: C.accent, border: "none", borderRadius: 999,
                  padding: "5px 12px", fontFamily: "'Outfit','DM Sans',sans-serif",
                  fontSize: 11, fontWeight: 600, color: "#fff",
                  cursor: "pointer", outline: "none", whiteSpace: "nowrap",
                }}>
                  {gmailSelected.size > 0 ? `Brief on ${gmailSelected.size}` : "Brief me"}
                </button>
              </div>

              {/* Email rows */}
              <div style={{ flex: 1, overflowY: "auto" }}>
                {gmailEmails.length === 0 && (
                  <div style={{ padding: "32px 0", textAlign: "center", fontFamily: mono, fontSize: 10, color: "#888", letterSpacing: "0.1em", textTransform: "uppercase" }}>
                    No messages found
                  </div>
                )}
                {gmailEmails.map(email => {
                  const selected = gmailSelected.has(email.id);
                  return (
                    <div key={email.id}
                      onClick={() => toggleGmailSelect(email.id)}
                      style={{
                        padding: "9px 12px", borderBottom: "1px solid #2A2A2A",
                        cursor: "pointer", display: "flex", gap: 9, alignItems: "flex-start",
                        background: selected ? `${C.accent}18` : "transparent",
                        borderLeft: selected ? `2px solid ${C.accent}` : "2px solid transparent",
                        transition: "background 0.1s",
                      }}
                      onMouseEnter={e => { if (!selected) e.currentTarget.style.background = "#222222"; }}
                      onMouseLeave={e => { if (!selected) e.currentTarget.style.background = "transparent"; }}
                    >
                      {/* Unread dot */}
                      <div style={{ width: 6, height: 6, borderRadius: "50%", flexShrink: 0, marginTop: 5,
                        background: email.unread ? C.accent : "transparent",
                        border: email.unread ? "none" : "1px solid #333",
                      }}/>
                      <div style={{ flex: 1, minWidth: 0 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 6, marginBottom: 2 }}>
                          <span style={{ fontFamily: "'Outfit','DM Sans',sans-serif", fontSize: 11, fontWeight: email.unread ? 700 : 500,
                            color: email.unread ? "#E8E8E8" : "#AAA",
                            overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 160,
                          }}>
                            {parseFrom(email.from)}
                          </span>
                          <span style={{ fontFamily: mono, fontSize: 9, color: "#666", flexShrink: 0 }}>
                            {fmtGmailDate(email.date)}
                          </span>
                        </div>
                        <div style={{ fontFamily: "'Outfit','DM Sans',sans-serif", fontSize: 11, fontWeight: email.unread ? 600 : 400,
                          color: email.unread ? "#E8E8E8" : "#AAA",
                          overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", marginBottom: 2,
                        }}>
                          {email.subject}
                        </div>
                        <div style={{ fontFamily: "'Outfit','DM Sans',sans-serif", fontSize: 10, color: "#888",
                          overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
                        }}>
                          {email.snippet}
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}


function InboxCharacter({ unreadCount, isOpen, notionOk, collapsed, onClick, isThinking }) {
  // ── Glyph orbit definitions ──────────────────────────────────────────────
  const GLYPHS = [
    { id:0, shape:'diamond',  sz:6,  r:32, spd:0.00038, wob:7,  wf:0.0016, ph:0,    always:true  },
    { id:1, shape:'dot',      sz:4,  r:40, spd:0.00025, wob:9,  wf:0.0012, ph:2.09, always:true  },
    { id:2, shape:'triangle', sz:6,  r:26, spd:0.00046, wob:5,  wf:0.0022, ph:4.19, always:true  },
    { id:3, shape:'dot',      sz:3,  r:48, spd:0.00019, wob:11, wf:0.0009, ph:1.05, always:false },
    { id:4, shape:'diamond',  sz:4,  r:22, spd:0.00058, wob:4,  wf:0.0030, ph:3.30, always:false },
    { id:5, shape:'triangle', sz:4,  r:54, spd:0.00016, wob:14, wf:0.0007, ph:5.50, always:false },
  ];

  // ── State ────────────────────────────────────────────────────────────────
  const [glowPulse,  setGlowPulse]  = useState(false);
  const [eyePos,     setEyePos]     = useState({x:0, y:0});
  const [isBlinking, setIsBlinking] = useState(false);
  const [isHovered,  setIsHovered]  = useState(false);
  const [isFlipping, setIsFlipping] = useState(false);
  const [isWiggling, setIsWiggling] = useState(false);
  const prevUnread  = useRef(unreadCount);
  const rafRef      = useRef(null);
  const eyeRef      = useRef(null);
  const blink_t     = useRef(null);
  const eye_t       = useRef(null);
  const glyphEls    = useRef(Array.from({length:6}, () => null));

  const hasUnread = unreadCount > 0;
  const bodySize  = isOpen ? 20 : 56;

  // ── RAF orbit loop (no React re-renders) ─────────────────────────────────
  useEffect(() => {
    const animate = ts => {
      GLYPHS.forEach((g, i) => {
        const el = glyphEls.current[i];
        if (!el) return;
        const active = g.always || hasUnread;
        if (!active) { el.style.opacity = '0'; return; }
        const r  = g.r + g.wob * Math.sin(ts * g.wf + g.ph * 0.7);
        const a  = g.ph + ts * g.spd;
        const ex = r * Math.cos(a);
        const ey = r * Math.sin(a) * 0.58; // ellipse flatten
        el.style.transform = `translate(${ex}px, ${ey}px)`;
      });
      rafRef.current = requestAnimationFrame(animate);
    };
    rafRef.current = requestAnimationFrame(animate);
    return () => cancelAnimationFrame(rafRef.current);
  }, [hasUnread]);

  // ── Eye wander ───────────────────────────────────────────────────────────
  useEffect(() => {
    if (isOpen) return;
    const tick = () => {
      eye_t.current = setTimeout(() => {
        // Always move — range varies: small drift or big look-around
        const big = Math.random() < 0.35;
        const ex=(Math.random()-.5)*(big?11:6), ey=(Math.random()-.5)*(big?8:4.5);
        eyePosRef.current={x:ex,y:ey}; setEyePos({x:ex,y:ey});
        tick();
      }, 1200 + Math.random() * 2200);
    };
    tick();
    return () => clearTimeout(eye_t.current);
  }, [isOpen]);

  // ── Blink (occasional double-blink) ─────────────────────────────────────
  useEffect(() => {
    if (isOpen) return;
    const tick = () => {
      blink_t.current = setTimeout(() => {
        setIsBlinking(true);
        setTimeout(() => {
          setIsBlinking(false);
          if (Math.random() < 0.28) setTimeout(() => { setIsBlinking(true); setTimeout(() => setIsBlinking(false), 90); }, 230);
        }, 105);
        tick();
      }, 2500 + Math.random() * 4200);
    };
    tick();
    return () => clearTimeout(blink_t.current);
  }, [isOpen]);


  // ── Bounce on new message ────────────────────────────────────────────────
  useEffect(() => {
    if (unreadCount > prevUnread.current) {
      setIsWiggling(true);
      setTimeout(() => setIsWiggling(false), 700);
      flameEnergy.current = 1.0; // surge on new unread
    }
    prevUnread.current = unreadCount;
  }, [unreadCount]);

  // ── Listen for external flame-surge events (automation runs, coord thinking) ─
  useEffect(() => {
    const handler = e => {
      flameEnergy.current = e.detail?.hold ? 0.9 : 1.0;
    };
    window.addEventListener('flame-surge', handler);
    return () => window.removeEventListener('flame-surge', handler);
  }, []);

  // ── Click handler ────────────────────────────────────────────────────────
  const handleClick = () => {
    setIsFlipping(true);
    setTimeout(() => setIsFlipping(false), 460);
    onClick();
  };

  // ── Body style ───────────────────────────────────────────────────────────
  // SVG organic diamond — path animated via RAF
  const svgRef       = useRef(null);
  const pathRef      = useRef(null);
  const morphT       = useRef(0);
  const eyeContainerRef = useRef(null);
  const eyePosRef       = useRef({x:0, y:0}); // target
  const eyeSmoothed     = useRef({x:0, y:0}); // lerped toward target each RAF frame
  const mouthRef     = useRef(null);
  const mouthSmoothed = useRef({ x: 0, y: 0, open: 0 }); // lerped mouth state
  const tongue0Ref   = useRef(null);
  const tongue1Ref   = useRef(null);
  const tongue2Ref   = useRef(null);
  const tongueState  = useRef([
    { active:false, x:0, y:0, vx:0, vy:0, r:2, op:0, age:0, maxAge:52 },
    { active:false, x:0, y:0, vx:0, vy:0, r:2, op:0, age:0, maxAge:52 },
    { active:false, x:0, y:0, vx:0, vy:0, r:2, op:0, age:0, maxAge:52 },
  ]);
  const nextSpawn    = useRef([0, 0, 0]); // per-peak spawn timers
  const flameEnergy  = useRef(0);          // 0=idle 1=surging, decays over time

  useEffect(() => {
    if (isOpen) return;
    const S = bodySize, H = S / 2;
    let raf;

    // ── Organic multi-peak flame path ────────────────────────────────────────
    // Builds a smooth path through 3 independent peaks using cubic beziers.
    // peaks = [{x, y}, ...] left-to-right, by = base Y, flatW = half flat base,
    // cp = corner pull (horizontal tangent at base corners).
    // ── Organic multi-peak flame path ────────────────────────────────────────
    // peaks: [{x, y, lean}]  lean ∈ (-1,+1) — negative = leans left, positive = right
    // Asymmetric bezier handles make each peak tilt like a real flame tongue.
    // valleyGap controls how deep/clear the valley is between peaks.
    const buildFlamePath = (peaks, by, flatW, cp) => {
      const lx = peaks[0].x - flatW;
      const rx = peaks[peaks.length - 1].x + flatW;
      const n  = peaks.length;

      // Tighter handles than before → peaks taper more before the tip
      const handles = p => {
        const ht   = p.y;                          // peak tip y
        const base = 3.5 + (by - ht) * 0.10;      // taller = slightly wider, but lean-asymmetric
        const L    = p.lean || 0;                  // -1..+1
        // Leading side (direction of lean) gets a shorter handle → steeper rise
        // Trailing side gets longer → gentle slope away
        return {
          lh: Math.max(1.5, base * (1 - L * 0.55)),
          rh: Math.max(1.5, base * (1 + L * 0.55)),
        };
      };

      // Valley sits close to the taller peak — clear but not knife-deep
      const valleyY = (a, b) => {
        const deeper = Math.max(a.y, b.y);
        return deeper + 5 + Math.abs(b.y - a.y) * 0.10;
      };

      let d = 'M ' + lx + ',' + by + ' L ' + rx + ',' + by;

      // Right base corner → rightmost peak
      const pr   = peaks[n - 1];
      const hr   = handles(pr);
      const vy_r = valleyY(pr, peaks[n - 2] || pr);
      d += ' C ' + (rx + cp) + ',' + by
         + ' ' + (pr.x + hr.rh) + ',' + vy_r
         + ' ' + pr.x + ',' + pr.y;

      // Traverse peaks right → left through valleys
      for (let i = n - 2; i >= 0; i--) {
        const cur = peaks[i];
        const prv = peaks[i + 1];
        const hc  = handles(cur);
        const hp  = handles(prv);
        const vy  = valleyY(prv, cur);
        d += ' C ' + (prv.x - hp.lh) + ',' + vy
           + ' ' + (cur.x + hc.rh) + ',' + vy
           + ' ' + cur.x + ',' + cur.y;
      }

      // Leftmost peak → left base corner
      const pl   = peaks[0];
      const hl   = handles(pl);
      const vy_l = valleyY(pl, peaks[1] || pl);
      d += ' C ' + (pl.x - hl.lh) + ',' + vy_l
         + ' ' + (lx - cp) + ',' + by
         + ' ' + lx + ',' + by + ' Z';

      return d;
    };

    // ── Raindrop lick path: fat round top, tip pointing DOWN ─────────────────
    // cx/cy = centre of fat part, r = radius of round top
    const dropPath = (cx, cy, r) => {
      const tipY = cy + r * 1.55;  // tip below centre
      return (
        'M ' + cx + ',' + tipY + ' ' +
        'C ' + (cx + r * 0.85) + ',' + (cy + r * 0.95) + ' ' +
               (cx + r)        + ',' + (cy + r * 0.4)  + ' ' +
               (cx + r)        + ',' + cy + ' ' +
        // upper semicircle (CCW = sweep 0, goes over the top)
        'A ' + r + ',' + r + ' 0 0,0 ' + (cx - r) + ',' + cy + ' ' +
        'C ' + (cx - r)        + ',' + (cy + r * 0.4)  + ' ' +
               (cx - r * 0.85) + ',' + (cy + r * 0.95) + ' ' +
               cx + ',' + tipY + ' Z'
      );
    };

    const tick = ts => {
      if (!pathRef.current) { raf = requestAnimationFrame(tick); return; }
      const t = ts * 0.001;
      const n = (f, p, a) => Math.sin(t * f + p) * a;

      // ── Energy ───────────────────────────────────────────────────────────
      const baseEnergy = 0.15;
      if (isThinking) flameEnergy.current = Math.max(flameEnergy.current, 0.75);
      flameEnergy.current = Math.max(0, flameEnergy.current - 0.004);
      const E = baseEnergy + flameEnergy.current; // 0.15–1.15

      // ── Leader peak (dominant, centre-ish) ───────────────────────────────
      const leaderSway  = n(0.9, 0.0, 3.5 + E * 4) + n(2.3, 1.2, 1.8 + E * 2);
      const leaderFlick = n(1.4, 0.7, 3.0 + E * 5) + n(3.5, 2.1, 1.2 + E * 2);
      const leaderX = H + leaderSway;
      const leaderY = 6 + Math.max(0, 8 - E * 10) + leaderFlick;
      // Lean follows sway direction — leans into where it's heading
      const leaderLean = leaderSway / (3.5 + E * 4 + 1.8 + E * 2 + 0.01) * 0.6;

      // ── Right follower ────────────────────────────────────────────────────
      const rightX    = H + 12 + leaderSway * 0.4 + n(1.8, 0.5, 2.2 + E * 1.5);
      const rightY    = leaderY + 5 + n(2.1, 1.8, 3.5 + E * 4) + n(3.8, 0.9, 1.5);
      const rightLean = 0.3 + n(1.5, 0.8, 0.25);  // slight rightward tilt

      // ── Left follower — organically merges in/out ─────────────────────────
      // mergeW oscillates 0→1 slowly (~38s period).  0 = fully merged into leader.
      const mergeRaw = 0.5 + 0.5 * Math.sin(t * 0.165 + 2.1);
      const mergeW   = Math.max(0, Math.min(1, (mergeRaw - 0.15) / 0.55)); // 0..1 smoothed
      const leftXFull  = H - 11 + leaderSway * 0.3 + n(1.5, 2.4, 1.8 + E * 1.2);
      const leftYFull  = leaderY + 7 + n(1.7, 3.1, 4.0 + E * 4.5) + n(4.2, 1.3, 1.2);
      const leftLeanFull = -0.35 + n(1.2, 1.9, 0.2); // slight leftward tilt
      // Lerp toward leader when mergeW is low
      const leftX    = leftXFull  * mergeW + leaderX * (1 - mergeW);
      const leftY    = leftYFull  * mergeW + leaderY * (1 - mergeW);
      const leftLean = leftLeanFull * mergeW;

      const rawPeaks = [
        { x: leftX,   y: leftY,   lean: leftLean   },
        { x: leaderX, y: leaderY, lean: leaderLean },
        { x: rightX,  y: rightY,  lean: rightLean  },
      ];

      // Clamp within viewport
      const peaks = rawPeaks.map(p => ({
        x:    Math.max(4, Math.min(S - 4, p.x)),
        y:    Math.max(2, Math.min(H,     p.y)),
        lean: p.lean,
      }));

      const baseY = S - 2, flatW = 5, cp = 8;
      pathRef.current.setAttribute('d', buildFlamePath(peaks, baseY, flatW, cp));

      // ── Eyes follow leader — lerp wander toward target for smooth glide ────
      if (eyeContainerRef.current) {
        const eyeBodyY = leaderY + (baseY - leaderY) * 0.72 - H;
        const eyeBodyX = leaderX - H;
        // Lerp smoothed position toward target (lerpK per frame ≈ 0.055 @ 60fps)
        const lerpK = 0.055;
        const es = eyeSmoothed.current;
        const et = eyePosRef.current;
        es.x += (et.x - es.x) * lerpK;
        es.y += (et.y - es.y) * lerpK;
        eyeContainerRef.current.style.transform =
          'translate(' + (eyeBodyX + es.x) + 'px, ' + (eyeBodyY + es.y) + 'px)';
      }

      // ── Expressive mouth — lazily follows eyes, opens when eyes are far from base ─
      if (mouthRef.current) {
        // Mouth sits below the eyes, same horizontal track
        const eyeBodyY = leaderY + (baseY - leaderY) * 0.72 - H;
        const eyeBodyX = leaderX - H;
        const mouthTargetX = eyeBodyX;
        const mouthTargetY = eyeBodyY + 7.5; // below eyes

        // Openness: how far are the eyes from the base? More distance = more open
        const eyeDistFromBase = baseY - (leaderY + (baseY - leaderY) * 0.72);
        const maxDist = S * 0.55;
        const rawOpen = Math.max(0, Math.min(1, eyeDistFromBase / maxDist));
        // Add energy boost — surging makes mouth more expressive
        const openTarget = Math.min(1, rawOpen + E * 0.15);

        // Lazier lerp than eyes (K=0.035 vs 0.055) for that dragging feel
        const ms = mouthSmoothed.current;
        const mLerpK = 0.035;
        ms.x    += (mouthTargetX - ms.x) * mLerpK;
        ms.y    += (mouthTargetY - ms.y) * mLerpK;
        ms.open += (openTarget - ms.open) * mLerpK;

        const mOpen = ms.open;

        // Expression: morph between smile (low open), neutral O (mid), and surprise O (high)
        const mw = 2.2 + mOpen * 1.8;  // width grows slightly
        const mh = 0.4 + mOpen * 3.2;  // height: thin line → tall oval
        // Smile curve: positive when mostly closed, flattens when surprised
        const smileCurve = Math.max(0, (1 - mOpen * 1.8)) * 1.5;
        // Tiny breathing wobble
        const breathe = Math.sin(t * 1.8 + 0.5) * 0.15 * (1 + E);

        // Build mouth as a path: ellipse with optional smile upturn
        const mx = H + ms.x;
        const my = H + ms.y + breathe;
        // For very closed mouth: a curved smile line. For open: an ellipse.
        if (mOpen < 0.12) {
          // Smile line
          const sw = mw * 0.9;
          mouthRef.current.setAttribute('d',
            'M ' + (mx - sw) + ',' + my +
            ' Q ' + mx + ',' + (my + smileCurve + 0.8) +
            ' ' + (mx + sw) + ',' + my
          );
          mouthRef.current.setAttribute('fill', 'none');
          mouthRef.current.setAttribute('stroke', '#0d1f06');
          mouthRef.current.setAttribute('stroke-width', '0.7');
          mouthRef.current.setAttribute('stroke-linecap', 'round');
          mouthRef.current.setAttribute('opacity', '0.6');
        } else {
          // Open mouth ellipse — rounded rect via path
          const rx = mw * 0.5;
          const ry = mh * 0.5;
          mouthRef.current.setAttribute('d',
            'M ' + (mx - rx) + ',' + my +
            ' A ' + rx + ',' + ry + ' 0 1,0 ' + (mx + rx) + ',' + my +
            ' A ' + rx + ',' + ry + ' 0 1,0 ' + (mx - rx) + ',' + my + ' Z'
          );
          mouthRef.current.setAttribute('fill', '#0d1f06');
          mouthRef.current.setAttribute('stroke', 'none');
          mouthRef.current.setAttribute('stroke-width', '0');
          mouthRef.current.setAttribute('opacity', String(0.35 + mOpen * 0.4));
        }
      }

      // ── Per-peak raindrop lick particles ─────────────────────────────────
      const tRefs  = [tongue0Ref.current, tongue1Ref.current, tongue2Ref.current];
      const parts  = tongueState.current;
      const spawns = nextSpawn.current;
      // Slightly less frequent than before: base interval lengthened
      const spawnBase = 700 - E * 200; // 500ms (surging) → 700ms (idle)

      peaks.forEach((pk, pi) => {
        const part = parts[pi];
        const el   = tRefs[pi];
        if (!el) return;

        if (!part.active && ts > spawns[pi]) {
          part.active = true;
          part.x      = pk.x + (Math.random() - 0.5) * 3;
          part.y      = pk.y;                         // start at peak tip
          part.vx     = (Math.random() - 0.5) * 0.45;
          part.vy     = 0.85 + Math.random() * 0.65 + E * 0.35;
          // Size varies: small wisps to chunky drops
          part.r      = 1.6 + Math.random() * 2.2 + E * 0.5;
          part.op     = 0.70 + Math.random() * 0.20;
          part.age    = 0;
          part.maxAge = 40 + Math.floor(Math.random() * 30);
          spawns[pi]  = ts + spawnBase + Math.random() * 500;
        }

        if (!part.active) { el.setAttribute('opacity', '0'); return; }
        part.age++;
        part.x  += part.vx;
        part.y  -= part.vy;   // rises upward
        part.vy *= 0.983;
        part.r  *= 0.977;     // shrinks
        part.op  = part.op * (1 - part.age / (part.maxAge * 2.6));
        if (part.age >= part.maxAge || part.r < 0.3 || part.op < 0.03) {
          part.active = false; el.setAttribute('opacity', '0'); return;
        }
        el.setAttribute('d',       dropPath(part.x, part.y, part.r));
        el.setAttribute('opacity', String(Math.max(0, part.op)));
      });

      raf = requestAnimationFrame(tick);
    };
    raf = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(raf);
  }, [isOpen, bodySize, isThinking]);



  const getBody = () => {
    const S = bodySize;
    if (isOpen) return (<div style={{width:22,height:3,borderRadius:999,background:'#7DC143',transition:'all 0.42s cubic-bezier(0.34,1.56,0.64,1)'}}/>);
    return (
      <svg ref={svgRef} width={S} height={S} viewBox={`0 0 ${S} ${S}`}
        style={{overflow:'visible',display:'block',flexShrink:0,
          filter:glowPulse?'brightness(1.4)':'brightness(1)',
          transition:glowPulse?'filter 0.12s ease':'filter 1.1s ease'}}>
        <defs>
          <linearGradient id="flameGrad" x1="0" y1="1" x2="0" y2="0" gradientUnits="objectBoundingBox">
            <stop offset="0%"   stopColor="#a8e05a"/>
            <stop offset="100%" stopColor={C.accent}/>
          </linearGradient>
        </defs>
        <path ref={pathRef} fill="url(#flameGrad)"/>
        <path ref={tongue0Ref} fill="#9dd84a" opacity="0" style={{pointerEvents:"none"}}/>
        <path ref={tongue1Ref} fill="#9dd84a" opacity="0" style={{pointerEvents:"none"}}/>
        <path ref={tongue2Ref} fill="#9dd84a" opacity="0" style={{pointerEvents:"none"}}/>
        {/* Expressive mouth */}
        <path ref={mouthRef} fill="none" opacity="0" style={{pointerEvents:"none"}}/>
      </svg>
    );
  };

  const showEye = !isOpen;

  const ORBIT_R = 64; // orbit container size (radius*2 + buffer)
  const showPill   = !collapsed && !isOpen;
  const showOrbits = !collapsed;

  return (
    <div style={{ display:'flex', alignItems:'center', pointerEvents:'none' }}>

      {/* ── Orbit + character zone ── */}
      <div style={{ position:'relative', width:56, height:56, flexShrink:0, pointerEvents:'none' }}>

        {/* Orbit layer — full-size absolute canvas centered on char */}
        <div style={{
          position:'absolute',
          left: 28 - ORBIT_R/2, top: 28 - ORBIT_R/2,
          width: ORBIT_R, height: ORBIT_R,
          pointerEvents:'none', zIndex:1,
          overflow:'visible',
          opacity: showOrbits ? 1 : 0,
          transition: 'opacity 0.2s ease',
        }}>
          {GLYPHS.map((g, i) => {
            const active = g.always || hasUnread;
            return (
              /* Outer: position updated by RAF via ref */
              <div key={g.id}
                ref={el => glyphEls.current[i] = el}
                style={{
                  position:'absolute',
                  left: ORBIT_R/2, top: ORBIT_R/2,
                  width:0, height:0,
                  willChange:'transform',
                  transition: 'opacity 0.8s ease',
                  opacity: active ? 1 : 0,
                }}
              >
                {/* Inner: opacity pulse via CSS animation only */}
                <div style={{
                  position:'absolute',
                  left: -g.sz/2, top: -g.sz/2,
                  animation: active ? `glyphPulse ${3.2 + g.id * 0.85}s ease-in-out ${g.id * 0.52}s infinite` : 'none',
                }}>
                  {g.shape === 'diamond' && (
                    <svg width={g.sz} height={g.sz} viewBox="0 0 10 10" style={{display:'block'}}>
                      <polygon points="5,0 10,5 5,10 0,5" fill={C.accent}/>
                    </svg>
                  )}
                  {g.shape === 'dot' && (
                    <div style={{width:g.sz, height:g.sz, borderRadius:'50%', background:'#7DC143'}}/>
                  )}
                  {g.shape === 'triangle' && (
                    <svg width={g.sz} height={g.sz} viewBox="0 0 10 10" style={{display:'block'}}>
                      <polygon points="5,0 10,10 0,10" fill={C.accent}/>
                    </svg>
                  )}
                </div>
              </div>
            );
          })}
        </div>

        {/* Character — clickable, centered in 56x56 */}
        <div
          onClick={handleClick}
          onMouseEnter={() => setIsHovered(true)}
          onMouseLeave={() => setIsHovered(false)}
          style={{
            position:'absolute', left:'50%', top:'50%',
            transform:'translate(-50%,-50%)',
            zIndex:3, cursor:'pointer', pointerEvents:'all',
          }}
        >
          {/* Unread badge */}
          {hasUnread && (
            <div style={{
              position:'absolute', top:-7, right:-9, zIndex:10,
              background:'#FF4800', color:'#fff',
              fontFamily:"'Outfit',sans-serif", fontSize:9, fontWeight:700,
              minWidth:15, height:15, borderRadius:999,
              display:'flex', alignItems:'center', justifyContent:'center',
              padding:'0 3px',
              boxShadow:'0 1px 6px rgba(125,193,67,0.5)',
              animation:'charBadgePop 0.25s cubic-bezier(0.34,1.56,0.64,1)',
            }}>
              {unreadCount > 99 ? '99+' : unreadCount}
            </div>
          )}

          {/* Flip + hover squish + wiggle wrapper */}
          <div style={{
            transform: isFlipping ? 'rotateY(180deg)' : isHovered && !isOpen ? 'scaleX(1.18) scaleY(0.84)' : 'none',
            transition: isFlipping ? 'transform 0.46s ease' : 'transform 0.13s cubic-bezier(0.34,1.56,0.64,1)',
            animation: isWiggling ? 'charWiggle 0.7s ease'
              : hasUnread && !isOpen ? 'charPulse 2.8s ease-in-out infinite' : 'none',
            display:'flex', alignItems:'center', justifyContent:'center',
            perspective:'200px',
          }}>
            {/* Body */}
            <div style={{ position:'relative', display:'flex', alignItems:'center', justifyContent:'center' }}>
              {getBody()}
              
              {showEye && (
                <div ref={eyeContainerRef} style={{
                  position:'absolute',
                  pointerEvents:'none',
                  display:'flex', alignItems:'center', gap: 5,
                  zIndex:2,
                }}>
                  {[0, 1].map(i => (
                    <div key={i} style={{
                      position:'relative',
                      width: isBlinking ? 7 : 5.5,
                      height: isBlinking ? 2 : 5.5,
                      borderRadius: isBlinking ? '2px' : '50%',
                      background:'#0d1f06',
                      boxShadow:'0 1.5px 3px rgba(0,0,0,0.45), 0 0.5px 1px rgba(0,0,0,0.3)',
                      transition:'width 0.07s ease, height 0.07s ease, border-radius 0.07s ease',
                      flexShrink:0,
                      overflow:'hidden',
                    }}>
                      {!isBlinking && (
                        <div style={{
                          position:'absolute', top:'14%', right:'14%',
                          width:'32%', height:'32%',
                          borderRadius:'50%',
                          background:'rgba(255,255,255,0.82)',
                          pointerEvents:'none',
                        }}/>
                      )}
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>

      {/* ── Connected pill, extends right — hidden when sidebar collapsed ── */}
      {showPill && <div style={{
        display:'flex', alignItems:'center', gap:5,
        background: 'rgba(20,20,20,0.72)',
        backdropFilter:'blur(6px)',
        border:`1px solid ${(notionOk ?? true) ? '#7DC14340' : '#FF480040'}`,
        borderRadius:999,
        padding:'3px 10px 3px 8px',
        marginLeft:6,
        pointerEvents:'none',
        transition:'all 0.5s ease',
        opacity: isOpen ? 0.5 : 0.88,
      }}>
        <div style={{
          width:6, height:6, borderRadius:'50%', flexShrink:0,
          background:(notionOk ?? true) ? '#7DC143' : '#FF4800',
          boxShadow:(notionOk ?? true) ? '0 0 6px #7DC14399' : '0 0 6px #FF480099',
          transition:'all 0.5s ease',
        }}/>
        <span style={{
          fontFamily:"'Outfit',sans-serif",
          fontSize:10, fontWeight:500,
          letterSpacing:'0.06em', textTransform:'uppercase',
          color:(notionOk ?? true) ? '#7DC143' : '#FF4800',
          whiteSpace:'nowrap',
          transition:'color 0.5s ease',
        }}>
          {(notionOk ?? true) ? 'Connected' : 'Disconnected'}
        </span>
      </div>}

    </div>
  );
}

/* ── ChoiceMessage ── renders clickable choice buttons from agent responses ── */
function ChoiceMessage({ choices, selected, onSelect }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 6, marginTop: 8 }}>
      {choices.map((c, idx) => {
        const isSelected = selected === idx;
        return (
          <button key={idx} onClick={() => { if (selected == null) onSelect(idx, c); }}
            style={{
              fontFamily: FONT, fontSize: 12, fontWeight: 500,
              background: isSelected ? C.accent + "18" : "#2D2D2D",
              color: isSelected ? C.accent : "#E8E8E8",
              border: `1px solid ${isSelected ? C.accent + "55" : "#333"}`,
              borderRadius: RADIUS.lg, padding: "8px 14px",
              cursor: selected == null ? "pointer" : "default",
              opacity: selected != null && !isSelected ? 0.45 : 1,
              textAlign: "left", transition: "all 0.12s",
            }}>
            {c}
          </button>
        );
      })}
    </div>
  );
}

/* ── StatusPill ── click-to-open popover replacing native <select> ── */
function StatusPill({ value, options, colorMap, onChange, disabled }) {
  const [open, setOpen] = React.useState(false);
  const ref = React.useRef(null);
  const col = colorMap?.[value] || "#888";

  React.useEffect(() => {
    if (!open) return;
    const handler = e => { if (ref.current && !ref.current.contains(e.target)) setOpen(false); };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [open]);

  return (
    <div ref={ref} style={{ position: "relative", display: "inline-block" }} onClick={e => e.stopPropagation()}>
      <button
        disabled={disabled}
        onClick={() => setOpen(o => !o)}
        style={{
          fontFamily: FONT, fontSize: 11, fontWeight: 500,
          background: "rgba(0,0,0,0.2)", color: "#fff", border: "none",
          borderRadius: RADIUS.pill, padding: "3px 12px",
          cursor: disabled ? "default" : "pointer",
          opacity: disabled ? 0.5 : 1, transition: "all 0.12s",
          display: "inline-flex", alignItems: "center", gap: 6,
          whiteSpace: "nowrap",
        }}>
        {value || "—"}
        <svg width="8" height="5" viewBox="0 0 8 5" fill="none" style={{ flexShrink: 0 }}>
          <path d="M1 1L4 4L7 1" stroke="#fff" strokeWidth="1.3" strokeLinecap="round"/>
        </svg>
      </button>
      {open && (
        <div style={{
          position: "absolute", top: "calc(100% + 4px)", left: 0, zIndex: 999,
          background: "#2A2A2A", border: "1px solid #444",
          borderRadius: RADIUS.lg, boxShadow: "0 8px 32px rgba(0,0,0,0.5)",
          minWidth: 140, padding: "4px 0",
          animation: "fadeUp 0.12s ease",
        }}>
          {options.map(opt => {
            const oc = colorMap?.[opt] || "#888";
            const active = opt === value;
            return (
              <div key={opt}
                onClick={() => { onChange(opt); setOpen(false); }}
                style={{
                  padding: "7px 12px", cursor: "pointer",
                  display: "flex", alignItems: "center", gap: 8,
                  background: active ? "rgba(255,255,255,0.1)" : "transparent",
                  transition: "background 0.1s",
                }}
                onMouseEnter={e => e.currentTarget.style.background = "rgba(255,255,255,0.1)"}
                onMouseLeave={e => e.currentTarget.style.background = active ? "rgba(255,255,255,0.1)" : "transparent"}>
                <span style={{
                  width: 7, height: 7, borderRadius: "50%",
                  background: oc, flexShrink: 0,
                }}/>
                <span style={{
                  fontFamily: FONT, fontSize: 11, fontWeight: active ? 600 : 400,
                  color: active ? oc : "#E8E8E8", letterSpacing: "0.02em",
                }}>{opt}</span>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}




function ProjectTableView({ active, onSelectProject }) {
  const mono = FONT;
  const { w: winW } = useWindowSize();
  const isMobile = winW < BP.mobile;

  const [rows,    setRows]    = React.useState(null);
  const [error,   setError]   = React.useState(null);
  const [search,  setSearch]  = React.useState("");
  const [sortKey, setSortKey] = React.useState("name");
  const [sortDir, setSortDir] = React.useState("asc");
  const [loaded,  setLoaded]  = React.useState(false);
  const [showAll, setShowAll] = React.useState(false);
  const [saving,  setSaving]  = React.useState({});

  const ACTIVE_STATUSES = ["Design","Waiting on Deposit","Waiting on Vendor","Awaiting PO","In Production","Quality Check","Shipping"];
  const STATUS_OPTS   = ["Design","Waiting on Deposit","Waiting on Vendor","Awaiting PO","In Production","Quality Check","Shipping","Delivered","Cancelled"];
  const PRIORITY_OPTS = ["Low","Medium","High","Critical"];
  const PRIORITY_COLOR = { High: "#E05252", Critical: "#C04040", Medium: "#C87820", Low: "#888" };

  const fetchRows = React.useCallback(async () => {
    setError(null);
    try {
      const pages = await queryAll(DB.projects);
      const parsed = pages.map(p => {
        const props = p.properties || {};
        let name = "Untitled";
        for (const v of Object.values(props)) {
          if (v.type === "title" && v.title?.[0]?.plain_text) { name = v.title[0].plain_text; break; }
        }
        const sProp = props["Status"] || Object.values(props).find(v => v.type === "status");
        const status = sProp?.select?.name || sProp?.status?.name || "";
        const priority = readProp(props["Priority"] || props["priority"]) || "";
        const vProp = props["Vendor"] || props["vendor"];
        const vendor = vProp ? (readProp(vProp) || "") : "";
        let vendorPropKey = "", targetPropKey = "", targetDate = "", actualInHands = "";
        for (const k of Object.keys(props)) {
          if ((props[k].type === "rich_text" || props[k].type === "title") && k.toLowerCase().includes("vendor")) { vendorPropKey = k; break; }
        }
        for (const [k, v] of Object.entries(props)) {
          if (v.type !== "date" || !v.date?.start) continue;
          const kl = k.toLowerCase();
          if (!targetDate && (kl.includes("target") || kl.includes("in-hands") || kl.includes("in hands"))) { targetDate = v.date.start; targetPropKey = k; }
          if (!actualInHands && kl.includes("actual") && (kl.includes("hand") || kl.includes("receipt"))) actualInHands = v.date.start;
        }
        if (!targetDate) {
          for (const [k, v] of Object.entries(props)) {
            if (v.type === "date" && v.date?.start) { targetDate = v.date.start; targetPropKey = k; break; }
          }
        }
        let deltaDays = null;
        if (targetDate && actualInHands) {
          deltaDays = Math.round((new Date(actualInHands + "T00:00:00") - new Date(targetDate + "T00:00:00")) / 86400000);
        }
        return { pageId: p.id, lastEdited: p.last_edited_time, name, status, priority, vendor, targetDate, actualInHands, deltaDays, vendorPropKey, targetPropKey };
      });
      setRows(parsed);
    } catch(e) { setError(e.message); setRows([]); }
  }, []);

  React.useEffect(() => {
    if (active && !loaded) { setLoaded(true); fetchRows(); }
  }, [active, loaded, fetchRows]);

  const filtered = React.useMemo(() => {
    if (!rows) return [];
    const q = search.toLowerCase().trim();
    const base = showAll ? rows : rows.filter(r => ACTIVE_STATUSES.includes(r.status));
    return base.filter(r => !q || r.name.toLowerCase().includes(q) || r.status.toLowerCase().includes(q) || r.vendor.toLowerCase().includes(q));
  }, [rows, search, showAll]);

  const sorted = React.useMemo(() => {
    return [...filtered].sort((a, b) => {
      if (sortKey === "deltaDays") {
        const an = a.deltaDays ?? Infinity, bn = b.deltaDays ?? Infinity;
        return sortDir === "asc" ? an - bn : bn - an;
      }
      const av = (a[sortKey] ?? "").toString().toLowerCase();
      const bv = (b[sortKey] ?? "").toString().toLowerCase();
      return (sortDir === "asc" ? 1 : -1) * (av < bv ? -1 : av > bv ? 1 : 0);
    });
  }, [filtered, sortKey, sortDir]);

  const toggleSort = k => { if (sortKey === k) setSortDir(d => d === "asc" ? "desc" : "asc"); else { setSortKey(k); setSortDir("asc"); } };
  const sortIcon  = k => sortKey === k ? (sortDir === "asc" ? " ↑" : " ↓") : "";

  const saveField = async (row, field, value) => {
    if (value === row[field]) return;
    const k = row.pageId + field;
    setSaving(s => ({ ...s, [k]: true }));
    setRows(rs => rs.map(r => r.pageId === row.pageId ? { ...r, [field]: value } : r));
    try {
      let properties = {};
      if (field === "status")     properties = { Status: { status: { name: value } } };
      if (field === "priority")   properties = { Priority: { select: { name: value } } };
      if (field === "vendor" && row.vendorPropKey) properties = { [row.vendorPropKey]: { rich_text: [{ text: { content: value } }] } };
      if (field === "targetDate" && row.targetPropKey) properties = { [row.targetPropKey]: { date: value ? { start: value } : null } };
      if (Object.keys(properties).length) {
        await fetch(`${WORKER_URL}/page/${row.pageId}`, { method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ properties }) });
      }
    } catch(e) { console.error("Save failed:", e); }
    setSaving(s => { const c = { ...s }; delete c[k]; return c; });
  };

  const thStyle = { fontFamily: FONT, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: "#888", padding: "8px 14px", textAlign: "left", userSelect: "none", whiteSpace: "nowrap", cursor: "pointer", fontWeight: 500 };
  const tdStyle = { fontFamily: FONT, fontSize: 12, color: "#E8E8E8", verticalAlign: "middle" };
  const fmtDate = iso => !iso ? "—" : new Date(iso + "T00:00:00").toLocaleDateString("en-US", { month: "short", day: "numeric", year: "2-digit" });

  const InlineStatusPill = ({ row, field, value, opts, colorMap }) => {
    const k = row.pageId + field;
    return <StatusPill value={value} options={opts} colorMap={colorMap} disabled={!!saving[k]}
      onChange={v => saveField(row, field, v)} />;
  };

  const InlineDateCell = ({ row, value }) => {
    const [v, setV] = React.useState(value || "");
    React.useEffect(() => setV(value || ""), [value]);
    const k = row.pageId + "targetDate";
    return (
      <input type="date" value={v} onChange={e => setV(e.target.value)}
        onBlur={e => saveField(row, "targetDate", e.target.value)}
        onClick={e => e.stopPropagation()} disabled={!!saving[k]}
        style={{ fontFamily: mono, fontSize: 11, background: "rgba(0,0,0,0.15)", color: v ? "#fff" : "rgba(255,255,255,0.5)", border: "1px solid rgba(255,255,255,0.2)", borderRadius: 4, padding: "2px 5px", outline: "none", cursor: "pointer", width: 118, colorScheme: "dark", opacity: saving[k] ? 0.5 : 1 }}
      />
    );
  };

  const InlineTextCell = ({ row, field, value }) => {
    const [v, setV] = React.useState(value || "");
    React.useEffect(() => setV(value || ""), [value]);
    const k = row.pageId + field;
    return (
      <input type="text" value={v} placeholder="—"
        onChange={e => setV(e.target.value)}
        onBlur={e => saveField(row, field, e.target.value)}
        onKeyDown={e => { if (e.key === "Enter") e.currentTarget.blur(); }}
        onClick={e => e.stopPropagation()} disabled={!!saving[k]}
        style={{ fontFamily: mono, fontSize: 11, background: "rgba(0,0,0,0.15)", color: "#fff", border: "1px solid rgba(255,255,255,0.2)", borderRadius: 4, padding: "2px 7px", outline: "none", width: 110, opacity: saving[k] ? 0.5 : 1 }}
      />
    );
  };

  const activeCount = (rows || []).filter(r => ACTIVE_STATUSES.includes(r.status)).length;

  return (
    <div style={{ display: active ? "flex" : "none", flex: 1, flexDirection: "column", background: "#1E1E1E", minHeight: 0, overflow: "hidden" }}>
      <div style={{ padding: isMobile ? "10px 12px" : "12px 32px", borderBottom: "1px solid #333", display: "flex", alignItems: "center", gap: 12, background: "#1A1A1A", flexShrink: 0, flexWrap: "wrap" }}>
        <div style={{ position: "relative", flex: isMobile ? "1" : "0 0 280px" }}>
          <svg style={{ position: "absolute", left: 9, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }} width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="#888" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
          <input value={search} onChange={e => setSearch(e.target.value)} placeholder="Search projects…"
            style={{ fontFamily: mono, fontSize: 11, color: "#E8E8E8", background: "#2D2D2D", border: "1px solid #333", padding: "6px 8px 6px 28px", outline: "none", width: "100%", boxSizing: "border-box", borderRadius: 6 }}/>
          {search && <button onClick={() => setSearch("")} style={{ position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)", background: "none", border: "none", cursor: "pointer", color: "#888", fontSize: 14 }}>×</button>}
        </div>
        <button onClick={() => setShowAll(v => !v)} style={{ background: showAll ? C.accent + "22" : "transparent", border: `1px solid ${showAll ? C.accent + "55" : "#333"}`, color: showAll ? C.accent : "#AAA", padding: "6px 14px", fontFamily: FONT, fontSize: 12, fontWeight: 500, cursor: "pointer", borderRadius: RADIUS.md }}>
          {showAll ? "All Projects" : `Active (${activeCount})`}
        </button>
        <button onClick={fetchRows} style={{ background: "transparent", border: "1px solid #333", padding: "6px 14px", fontFamily: FONT, fontSize: 12, fontWeight: 500, color: "#AAA", cursor: "pointer", borderRadius: RADIUS.md }}>Refresh</button>
        {rows !== null && <span style={{ fontFamily: FONT, fontSize: 12, color: "#888", marginLeft: "auto" }}>{sorted.length}{!showAll ? ` / ${(rows||[]).length}` : ""} projects</span>}
      </div>
      <div style={{ flex: 1, overflowY: "auto", minHeight: 0, padding: isMobile ? "12px 8px" : "20px 28px" }}>
        {rows === null && !error && <div style={{ fontFamily: FONT, fontSize: 12, color: "#888", padding: "40px 0", textAlign: "center" }}>Loading…</div>}
        {error && <div style={{ fontFamily: FONT, fontSize: 12, color: C.orange, padding: "20px 0" }}>Error: {error}</div>}
        {rows !== null && !error && (<>
          {/* Column header bar */}
          {!isMobile && <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr 1fr 1fr 0.7fr 0.8fr", padding: "0 20px", marginBottom: 6, background: "#1A1A1A", borderRadius: RADIUS.md }}>
            <span style={thStyle} onClick={() => toggleSort("name")}>Name{sortIcon("name")}</span>
            <span style={thStyle} onClick={() => toggleSort("status")}>Status{sortIcon("status")}</span>
            <span style={thStyle} onClick={() => toggleSort("priority")}>Priority{sortIcon("priority")}</span>
            <span style={thStyle} onClick={() => toggleSort("vendor")}>Vendor{sortIcon("vendor")}</span>
            <span style={thStyle} onClick={() => toggleSort("targetDate")}>Target{sortIcon("targetDate")}</span>
            <span style={thStyle} onClick={() => toggleSort("actualInHands")}>Actual{sortIcon("actualInHands")}</span>
            <span style={thStyle} onClick={() => toggleSort("deltaDays")}>Δ Days{sortIcon("deltaDays")}</span>
            <span style={thStyle} onClick={() => toggleSort("lastEdited")}>Updated{sortIcon("lastEdited")}</span>
          </div>}
          {sorted.length === 0 && <div style={{ fontFamily: FONT, fontSize: 12, color: "#888", textAlign: "center", padding: "40px 0" }}>No projects found</div>}
          {sorted.map((row, idx) => {
            const statusCol = STATUS_COLORS[row.status] || "#555";
            const deltaBadge = row.deltaDays != null ? (() => {
              const dc = row.deltaDays > 0 ? "#E05252" : row.deltaDays < 0 ? C.accent : "#9CA3AF";
              return <span style={{ fontFamily: FONT, fontSize: 11, fontWeight: 600, color: dc, background: dc + "22", borderRadius: RADIUS.sm, padding: "2px 7px" }}>{row.deltaDays > 0 ? "+" : ""}{row.deltaDays}d</span>;
            })() : <span style={{ color: "#888" }}>—</span>;
            return (
              <div key={row.pageId}
                style={{
                  animation: `rowReveal 0.2s ease ${idx * 0.02}s both`,
                  background: statusCol, border: "none",
                  borderRadius: 17, padding: isMobile ? "8px 16px" : "0 20px",
                  height: isMobile ? "auto" : 38,
                  marginBottom: 6, cursor: "pointer",
                  boxShadow: "0 2px 4px rgba(0,0,0,0.3)",
                  transition: "transform 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease",
                  display: isMobile ? "flex" : "grid",
                  gridTemplateColumns: isMobile ? undefined : "2fr 1fr 1fr 1fr 1fr 1fr 0.7fr 0.8fr",
                  flexDirection: isMobile ? "column" : undefined, gap: isMobile ? 6 : 0,
                  alignItems: "center",
                }}
                onMouseEnter={e => { e.currentTarget.style.transform = "translateY(-1px)"; e.currentTarget.style.boxShadow = "0 4px 10px rgba(0,0,0,0.4)"; e.currentTarget.style.filter = "brightness(1.12)"; }}
                onMouseLeave={e => { e.currentTarget.style.transform = ""; e.currentTarget.style.boxShadow = "0 2px 4px rgba(0,0,0,0.3)"; e.currentTarget.style.filter = ""; }}
                onClick={() => onSelectProject({ pageId: row.pageId, name: row.name, status: row.status })}>
                <div style={{ ...tdStyle, fontWeight: 600, minWidth: 0, color: "#fff" }}>
                  {isMobile && <div style={{ fontSize: 9, letterSpacing: "0.12em", textTransform: "uppercase", color: "rgba(255,255,255,0.6)", marginBottom: 2, fontFamily: FONT }}>Project</div>}
                  <span>{row.name}</span>
                </div>
                <div style={{ ...tdStyle, color: "#fff" }}><InlineStatusPill row={row} field="status" value={row.status} opts={STATUS_OPTS} colorMap={STATUS_COLORS} /></div>
                {!isMobile && <div style={{ ...tdStyle, color: "#fff" }}><InlineStatusPill row={row} field="priority" value={row.priority} opts={PRIORITY_OPTS} colorMap={PRIORITY_COLOR} /></div>}
                {!isMobile && <div style={{ ...tdStyle, color: "#fff" }}><InlineTextCell row={row} field="vendor" value={row.vendor} /></div>}
                <div style={{ ...tdStyle, color: "#fff" }}><InlineDateCell row={row} value={row.targetDate} /></div>
                {!isMobile && <div style={{ ...tdStyle, color: row.actualInHands ? "rgba(255,255,255,0.9)" : "rgba(255,255,255,0.5)", fontSize: 12 }}>{fmtDate(row.actualInHands)}</div>}
                {!isMobile && <div style={{ ...tdStyle, color: "#fff" }}>{deltaBadge}</div>}
                <div style={{ ...tdStyle, color: "rgba(255,255,255,0.6)", fontSize: 11 }}>{formatUpdated(row.lastEdited)}</div>
              </div>
            );
          })}
        </>)}
      </div>
    </div>
  );
}


export default function ProductionPM() {
  const mono = FONT;
  const { w: winW } = useWindowSize();
  const isMobile  = winW < BP.mobile;
  const isTablet  = winW < BP.tablet;
  const [messages, setMessages]     = useState([]);
  const [display, setDisplay]       = useState([]);
  const [input, setInput]           = useState("");
  const [loading, setLoading]       = useState(false);
  const [activeTool, setActiveTool] = useState(null);
  const [hovered, setHovered]       = useState(null);
  const [vizLoading, setVizLoading]   = useState(false);
  const [monthLoading, setMonthLoading]       = useState(false);
  const [twoWeeksLoading, setTwoWeeksLoading] = useState(false);
  const [poLoading, setPoLoading]             = useState(false);
  const [invLoading, setInvLoading]           = useState(false);
  const [reportLoading, setReportLoading]     = useState(false);
  const [timelineLoading, setTimelineLoading] = useState(false);
  const [timelineData, setTimelineData]       = useState(null);
  const [commentMap, setCommentMap]           = useState({}); // { [pageId]: comments[] }
  const [selectedProject, setSelectedProject] = useState(null); // { pageId, projectName, ... }
  const [menuOpen, setMenuOpen]               = useState(false);
  const menuRef = React.useRef(null);
  const [showNewProject, setShowNewProject]   = useState(false);
  const [appSection, setAppSection]            = useState("pm");
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [navDropOpen, setNavDropOpen]           = useState(false);
  const navPillRef = React.useRef(null);
  const [skuVersion, setSkuVersion]            = useState(0);
  // Sub-tab state hoisted so the side drawer can control all sections
  const [activeTab, setActiveTab]             = useState("calendar");   // PM
  const [calSub,    setCalSub]               = useState("calendar");   // PM calendar sub-tab
  const [invTab, setInvTab]                   = useState("inventory");  // Inventory
  const [designTab, setDesignTab]             = useState("file-directory"); // Design
  const [coordTab, setCoordTab]               = useState("chat");       // Coordinator
  const [vendorTab, setVendorTab]             = useState("cards");     // Vendors
  const [sysPanel, setSysPanel]               = useState("automations"); // System
  const [npForm, setNpForm]                   = useState({
    name: "", projectType: "", status: "Design", vendor: "", quantity: "", priority: "",
    startDate: new Date().toISOString().split("T")[0],
    creativeLockedDate: "", engineeringCompleteDate: "", finalProofDate: "",
    productionStart: "", productionEnd: "",
    shippingStart: "", shippingEnd: "", targetDate: "",
    market: "", riskStatus: "", nextAction: "",
    vendorsToQuote: "", risksDependencies: "", notes: "",
  });
  const [npStep, setNpStep]                   = useState("form"); // "form" | "review"
  const [npSubmitting, setNpSubmitting]       = useState(false);
  const [npPoFiles, setNpPoFiles]             = useState([]); // [{ name, mimeType, base64, status, id?, error? }]
  const [attachment, setAttachment]           = useState(null); // { type, name, base64?, text? }
  const [attachLoading, setAttachLoading]     = useState(false);
  const [inboxOpen, setInboxOpen]             = useState(false);
  const [inboxUnread, setInboxUnread]         = useState(0);
  const inboxRefreshRef = React.useRef(null);
  const [notionOk, setNotionOk]               = useState(true);
  React.useEffect(() => {
    const h = e => setNotionOk(e.detail.ok);
    window.addEventListener('notion-status', h);
    return () => window.removeEventListener('notion-status', h);
  }, []);
  const [agentConfig, setAgentConfig]         = useState(null);  // fetched from Notion Agent Config DB
  const [configSeeded, setConfigSeeded]       = useState(false);
  // Map of display-message-index → selected choice index (null = not yet chosen)
  const [choiceSelections, setChoiceSelections] = useState({});
  const bottomRef  = useRef(null);
  const taRef      = useRef(null);
  const fileRef    = useRef(null);
  const abortRef            = useRef(false);
  const abortControllerRef  = useRef(null);

  // Load agent config from Notion on mount — enables dynamic system prompts
  useEffect(() => {
    if (!DB.agentConfig) return; // skip if DB ID not yet set
    fetchAgentConfig(WORKER_URL, DB.agentConfig).then(config => {
      if (config) setAgentConfig(config);
    });
  }, []);

  // Poll for unread notification count every 60s
  // Queries only unread records — avoids loading the full notification history
  useEffect(() => {
    const checkUnread = async () => {
      try {
        const unread = await queryAll(DB.notifications, {
          property: "Status",
          select: { equals: "unread" },
        });
        setInboxUnread(unread.length);
      } catch { /* silently ignore */ }
    };
    checkUnread();
    const interval = setInterval(checkUnread, 60000);
    return () => clearInterval(interval);
  }, []);

  // ── Automation Queue Poller ────────────────────────────────────────────────
  // Polls the Automation Queue DB every 15s for pending jobs queued by the worker.
  // Executes them in-browser using the same logic as the manual play button.
  // This means ALL automation execution happens here — the worker only detects triggers.
  useEffect(() => {
    if (!DB.queue) return;

    // readProp is defined at module level (shared with AutomationsPanel)

    const markQueue = (queuePageId, status, result) =>
      fetch(`${WORKER_URL}/page/${queuePageId}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: {
          Status: { select: { name: status } },
          ...(result ? { Result: { rich_text: [{ text: { content: String(result).slice(0, 2000) } }] } } : {}),
        }}),
      });

    // writeChangelog is module-level — see top of file
    const executeQueueItem = async (item) => {
      const props = item.properties || {};
      const queuePageId = item.id;
      const ruleId    = readProp(props["Rule ID"]);
      const pageId    = readProp(props["Page ID"]);
      const action    = props.Action?.select?.name || "run_instruction";
      const instruction = readProp(props.Instruction) || "";
      const ruleName  = readProp(props.Name)?.replace(/ — \d{4}-.*$/, "") || "Automation";

      // Mark running immediately so concurrent polls don't double-execute
      await markQueue(queuePageId, "running", null);

      try {
        // ── FAST PATH: {{FieldName}} template instructions ──────────────────
        const templateVars = [...instruction.matchAll(/\{\{([^}]+)\}\}/g)].map(m => m[1].trim());

        if (templateVars.length > 0) {
          const inventoryFields = templateVars.some(v =>
            /warehouse|inventory|units|stock|qty|quantity|tin|pack|case|ext\./i.test(v)
          );
          const sourceDb = inventoryFields ? DB.skus : DB.projects;

          const lowMatch = instruction.match(/(?:less than|under|below|low.*?)(\d+)/i);
          const threshold = lowMatch ? parseInt(lowMatch[1]) : null;
          const numericField = templateVars.find(v =>
            /warehouse|inventory|units|stock|qty|count|ext\./i.test(v)
          );
          const filter = (threshold !== null && numericField)
            ? { property: numericField, number: { less_than: threshold } }
            : undefined;

          const pages = await queryAll(sourceDb, filter);
          if (!pages.length) {
            await markQueue(queuePageId, "done", "No matching rows — no notification posted");
            await writeChangelog(ruleName, "scanned inventory, no SKUs below threshold");
            return;
          }

          const items = [];
          for (const page of pages) {
            const p = page.properties || {};
            const titleKey = Object.keys(p).find(k => p[k].type === "title");
            const skuName = titleKey ? readProp(p[titleKey]) : null;
            if (!skuName) continue;
            const warehouseKey =
              Object.keys(p).find(k => /ext\.?\s*warehouse|external\s*warehouse/i.test(k) && p[k].type === "number") ||
              Object.keys(p).find(k => /warehouse/i.test(k) && p[k].type === "number");
            const qty = warehouseKey != null ? readProp(p[warehouseKey]) : null;
            items.push({ skuName, qty });
          }

          items.sort((a, b) => (a.qty ?? Infinity) - (b.qty ?? Infinity));
          const today = new Date().toLocaleDateString("en-US", { weekday: "long", month: "long", day: "numeric" });
          const critical = items.filter(i => i.qty !== null && i.qty < 50);
          const low      = items.filter(i => i.qty !== null && i.qty >= 50);
          const unknown  = items.filter(i => i.qty === null);

          // Build message formatted like a brief email — line breaks, readable sections
          let msg = `📦 Inventory Action Required — ${today}\n\n`;
          msg += `${items.length} SKU${items.length !== 1 ? "s" : ""} flagged for low external warehouse stock.`;
          if (critical.length) msg += ` ${critical.length} ${critical.length === 1 ? "is" : "are"} critically low (under 50 units).`;
          msg += `\n\n`;

          if (critical.length) {
            msg += `🔴 Critical — under 50 units:\n`;
            msg += critical.map(i => `  • ${i.skuName} — ${i.qty} units`).join("\n");
            msg += "\n\n";
          }
          if (low.length) {
            msg += `🟡 Low stock:\n`;
            msg += low.map(i => `  • ${i.skuName} — ${i.qty} units`).join("\n");
            msg += "\n\n";
          }
          if (unknown.length) {
            msg += `⚪ No warehouse data on file:\n`;
            msg += unknown.map(i => `  • ${i.skuName}`).join("\n");
            msg += "\n\n";
          }

          msg += `Please review each SKU, check for any POs already in flight, and kick off production orders where needed. Update inventory records once orders are confirmed.`;

          // Post notification using module-level helper (no duplicate fetch logic)
          await postNotification({ message: msg, source: ruleName, type: "alert" });
          setInboxUnread(c => c + 1);

          // Update rule fire count — uses cache seeded by checkScheduledRules (no extra GET)
          if (ruleId) {
            const nextCount = (_ruleFireCounts.get(ruleId) || 0) + 1;
            _ruleFireCounts.set(ruleId, nextCount);
            await fetch(`${WORKER_URL}/page/${ruleId}`, {
              method: "PATCH",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ properties: {
                "Last Fired": { date: { start: new Date().toISOString() } },
                "Fire Count": { number: nextCount },
              }}),
            });
          }

          const fastResult = `${items.length} SKU${items.length !== 1 ? "s" : ""} below threshold, alert posted to inbox`;
          await markQueue(queuePageId, "done", fastResult);
          await writeChangelog(ruleName, fastResult);
          return;
        }

        // ── SLOW PATH: Claude agentic loop ──────────────────────────────────
        // Uses module-level AUTO_TOOLS + AUTOMATION_SYSTEM (defined near top of file)
        if (action === "run_instruction" || action === "post_to_coordinator") {
          let notificationPosted = false;

          const autoMessages = [{ role: "user", content: instruction }];
          let summary = "";

          for (let i = 0; i < 8; i++) {
            const res = await fetch(ANTHROPIC_API, {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ model: "claude-haiku-4-5-20251001", max_tokens: 1500, system: AUTOMATION_SYSTEM, tools: AUTO_TOOLS, messages: autoMessages }),
            });
            const data = await res.json();
            if (!res.ok) throw new Error(data.error?.message || `API ${res.status}`);

            const content = data.content || [];
            autoMessages.push({ role: "assistant", content });
            const txt = content.filter(b => b.type === "text").map(b => b.text).join(" ").trim();
            if (txt) summary = cleanChangelogSummary(txt);
            if (data.stop_reason === "end_turn") break;

            if (data.stop_reason === "tool_use") {
              const toolResults = await Promise.all(
                content.filter(b => b.type === "tool_use").map(async tb => {
                  let result;
                  try {
                    if (tb.name === "post_notification") {
                      await postNotification({ message: tb.input.message, source: ruleName, type: tb.input.type || "alert" });
                      notificationPosted = true;
                      setInboxUnread(c => c + 1);
                      result = { ok: true };
                    } else {
                      result = { results: await queryAll(tb.input.database_id, tb.input.filter) };
                    }
                  } catch (e) { result = { error: e.message }; }
                  return { type: "tool_result", tool_use_id: tb.id, content: JSON.stringify(result) };
                })
              );
              autoMessages.push({ role: "user", content: toolResults });
            }
          }

          // Update fire count after slow-path execution too
          if (ruleId) {
            const nextCount = (_ruleFireCounts.get(ruleId) || 0) + 1;
            _ruleFireCounts.set(ruleId, nextCount);
            await fetch(`${WORKER_URL}/page/${ruleId}`, {
              method: "PATCH",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ properties: {
                "Last Fired": { date: { start: new Date().toISOString() } },
                "Fire Count": { number: nextCount },
              }}),
            });
          }

          const changelogNote = notificationPosted
            ? (summary || "executed, posted alert to inbox")
            : (summary || "executed — no notification posted");
          await markQueue(queuePageId, "done", changelogNote);
          await writeChangelog(ruleName, changelogNote);
        }
      } catch (err) {
        await markQueue(queuePageId, "failed", err.message);
        await writeChangelog(ruleName, `failed — ${err.message}`, true);
      }
    };

    // ── Schedule Trigger Checker ──────────────────────────────────────────────
    // Runs alongside the queue poller. Fetches all enabled rules with
    // trigger="schedule" and fires any whose interval has elapsed since Last Fired.
    // This is the ONLY trigger type that works for Notion-native edits, since
    // status_change/field_change only fire when changes go through the Worker proxy.
    const checkScheduledRules = async () => {
      try {
        const rulePages = await queryAll(DB.rules, {
          and: [
            { property: "Enabled",  checkbox: { equals: true } },
            { property: "Trigger",  select:   { equals: "schedule" } },
          ]
        });
        for (const page of rulePages) {
          const p = page.properties || {};
          const ruleName    = p.Name?.title?.[0]?.plain_text || "Unnamed";
          const rulePageId  = page.id;
          const actionRaw   = p["Action Config"]?.rich_text?.[0]?.plain_text || "{}";
          let actionConfig  = {};
          try { actionConfig = JSON.parse(actionRaw); } catch {}
          const instruction = actionConfig.instruction || actionConfig.message || p.Description?.rich_text?.[0]?.plain_text || "";
          const triggerRaw  = p["Trigger Config"]?.rich_text?.[0]?.plain_text || "{}";
          let triggerConfig = {};
          try { triggerConfig = JSON.parse(triggerRaw); } catch {}

          // Seed fire count cache so executeQueueItem doesn't need to re-fetch this page
          _ruleFireCounts.set(rulePageId, p["Fire Count"]?.number || 0);

          // interval_minutes defaults to 60 if not set
          const intervalMs  = (triggerConfig.interval_minutes || 60) * 60 * 1000;
          const lastFired   = p["Last Fired"]?.date?.start ? new Date(p["Last Fired"].date.start).getTime() : 0;
          const now         = Date.now();

          if (now - lastFired < intervalMs) continue; // not yet due

          // Dedupe: skip if there's already a pending/running queue entry for this rule
          const existing = await queryAll(DB.queue, {
            and: [
              { property: "Rule ID", rich_text: { equals: rulePageId } },
              { or: [
                { property: "Status", select: { equals: "pending" } },
                { property: "Status", select: { equals: "running" } },
              ]},
            ]
          });
          if (existing.length > 0) continue;

          // Write a pending queue item — same format as Worker-queued items
          const label = `${ruleName} — ${new Date().toISOString()}`;
          await fetch(`${WORKER_URL}/page`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              parent: { database_id: DB.queue },
              properties: {
                Name:        { title: [{ text: { content: label.slice(0, 200) } }] },
                "Rule ID":   { rich_text: [{ text: { content: rulePageId } }] },
                "Page ID":   { rich_text: [{ text: { content: "" } }] },
                Action:      { select: { name: p.Action?.select?.name || "run_instruction" } },
                Instruction: { rich_text: [{ text: { content: instruction.slice(0, 2000) } }] },
                Status:      { select: { name: "pending" } },
                "Queued At": { date: { start: new Date().toISOString() } },
              }
            })
          });

          console.log(`[schedule] queued "${ruleName}" (interval ${triggerConfig.interval_minutes || 60}m)`);
        }
      } catch (e) {
        console.warn("[checkScheduledRules]", e.message);
      }
    };

    const pollQueue = async () => {
      if (!DB.queue) return;
      try {
        const pending = await queryAll(DB.queue, {
          property: "Status",
          select: { equals: "pending" },
        });
        // Execute sequentially to avoid rate limit collisions
        for (const item of pending) {
          await executeQueueItem(item);
        }
      } catch { /* silently ignore poll errors */ }
    };

    const pollAll = async () => {
      await checkScheduledRules();
      await pollQueue();
    };

    pollAll(); // run immediately on mount
    const interval = setInterval(pollAll, 15000);
    return () => clearInterval(interval);
  }, []);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [display, loading, activeTool]);

  // Split an assistant reply into display messages.
  // If it contains <choices>...</choices>, emit a text bubble + a choices bubble.
  const parseAssistantMessage = (text) => {
    const choicesMatch = text.match(/<choices>([\s\S]*?)<\/choices>/i);
    if (!choicesMatch) return [{ type: "assistant", text }];
    const before = text.slice(0, choicesMatch.index).trim();
    const after  = text.slice(choicesMatch.index + choicesMatch[0].length).trim();
    const items = choicesMatch[1]
      .split("\n")
      .map(l => l.replace(/^\s*\d+[.)]\s*/, "").trim())
      .filter(Boolean);
    const msgs = [];
    const combined = [before, after].filter(Boolean).join("\n\n");
    if (combined) msgs.push({ type: "assistant", text: combined });
    if (items.length) msgs.push({ type: "choices", items });
    return msgs.length ? msgs : [{ type: "assistant", text }];
  };

  // Called when user clicks a choice option
  const handleChoiceSelect = useCallback((displayIdx, choiceIdx, choiceText) => {
    setChoiceSelections(prev => ({ ...prev, [displayIdx]: choiceIdx }));
    submit(choiceText);
  }, []);

  const submit = useCallback(async (text) => {
    const t = (text || input).trim();
    if ((!t && !attachment) || loading || vizLoading) return;
    setInput("");
    if (taRef.current) taRef.current.style.height = "22px";

    // Build content array for Claude — may include file + text
    let claudeContent;
    const displayParts = [];
    if (t) displayParts.push(t);

    if (attachment) {
      if (attachment.type === "pdf") {
        claudeContent = [
          { type: "document", source: { type: "base64", media_type: "application/pdf", data: attachment.base64 } },
          ...(t ? [{ type: "text", text: t }] : [{ type: "text", text: "Please analyze this document." }]),
        ];
      } else if (attachment.type === "text") {
        const fileBlock = `[File: ${attachment.name}]
\`\`\`
${attachment.text.slice(0, 40000)}
\`\`\``;
        claudeContent = (t ? `${t}

${fileBlock}` : fileBlock);
      }
      displayParts.unshift(`📎 ${attachment.name}`);
      setAttachment(null);
      if (fileRef.current) fileRef.current.value = "";
    } else {
      claudeContent = t;
    }

    const displayText = displayParts.join("\n");
    const userMsg = { role: "user", content: claudeContent };
    setDisplay((d) => [...d, { type: "user", text: displayText }]);
    abortRef.current = false;
    setLoading(true);
    setActiveTool(null);

    // CSV bulk path: skip the agentic loop, use runBulkCSV
    const isBulkCSV = attachment && attachment.type === "text" &&
      (attachment.name.match(/\.(csv|tsv|xlsx|xls)$/i));

    try {
      if (isBulkCSV) {
        const summary = await runBulkCSV({
          csvText: attachment.text,
          filename: attachment.name,
          instruction: t || "Update the database with this data.",
          dbId: DB.skus,
          onProgress: (label) => setActiveTool(label),
          abortRef,
        });
        setDisplay((d) => [...d, { type: "assistant", text: summary }]);
      } else {
        const { text: reply, history } = await runAgent(
          [...messages, userMsg],
          (toolName) => setActiveTool(TOOL_LABELS[toolName] || toolName),
          abortRef,
          abortControllerRef,
          buildSystemPrompt(DB, "pm", buildDynamicPrompt(agentConfig, DB, "pm")),
          { model: "claude-haiku-4-5-20251001", maxTokens: 2048, tools: PM_TOOLS }
        );
        setMessages(history);
        setDisplay((d) => [...d, ...parseAssistantMessage(reply)]);
      }
    } catch (err) {
      const msg = err.message;
      const friendly =
        msg === "ABORTED" ? "Stopped." :
        msg === "429" ? "Oops — we hit the API rate limit. Give it a moment and try again." :
        msg === "401" ? "Oops — there's an authentication issue with the API. The worker config may need a check." :
        msg === "500" ? "Oops — something went wrong on the server side. Let's try that again." :
        msg.startsWith("Agent exceeded") ? `⚠ ${msg}` :
        `Oops — that didn't go through (${msg}). Want to try again?`;
      setDisplay((d) => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setLoading(false);
      setActiveTool(null);
    }
  }, [input, loading, messages]);

  const handleVisualize = useCallback(async () => {
    if (loading || vizLoading) return;
    setVizLoading(true);
    setDisplay((d) => [...d, { type: "user", text: "Visualize Projects" }]);
    try {
      const { chartData, total, vendorData, projectsList } = await fetchVisualization();
      setDisplay((d) => [...d, { type: "chart", chartData, total, vendorData, projectsList }]);
    } catch (err) {
      const msg = err.message;
      const friendly =
        msg === "429" ? "Oops — hit the rate limit loading the visualization. Wait a moment and try again." :
        `Oops — couldn't load the visualization (${msg}). Let's try again.`;
      setDisplay((d) => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setVizLoading(false);
    }
  }, [loading, vizLoading]);

  const handleVisualizeMonth = useCallback(async () => {
    if (loading || vizLoading || monthLoading) return;
    setMonthLoading(true);
    setDisplay((d) => [...d, { type: "user", text: "Visualize Last 30 Days" }]);
    try {
      const { projects } = await fetchMonthData();
      setDisplay((d) => [...d, { type: "month", projects }]);
    } catch (err) {
      const msg = err.message;
      const friendly =
        msg === "429" ? "Oops — hit the rate limit. Give it a sec and try again." :
        `Oops — the last 30 days view didn't load (${msg}). Want to try again?`;
      setDisplay((d) => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setMonthLoading(false);
    }
  }, [loading, vizLoading, monthLoading]);

  const handleVisualizeTwoWeeks = useCallback(async () => {
    if (loading || vizLoading || monthLoading || twoWeeksLoading) return;
    setTwoWeeksLoading(true);
    setDisplay((d) => [...d, { type: "user", text: "Visualize Next 30 Days" }]);
    try {
      const { projects } = await fetchTwoWeeksData();
      setDisplay((d) => [...d, { type: "twoweeks", projects }]);
    } catch (err) {
      const msg = err.message;
      const friendly =
        msg === "429" ? "Oops — hit the rate limit. Give it a sec and try again." :
        `Oops — the next 30 days view didn't load (${msg}). Want to try again?`;
      setDisplay((d) => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setTwoWeeksLoading(false);
    }
  }, [loading, vizLoading, monthLoading, twoWeeksLoading]);

  const handleAnalyzePOs = useCallback(async () => {
    if (loading || vizLoading || poLoading) return;
    setPoLoading(true);
    setDisplay(d => [...d, { type: "user", text: "Show Current POs" }]);
    try {
      const report = await fetchPOAnalysis();
      if (report.noPos) {
        setDisplay(d => [...d, { type: "assistant",
          text: "No projects with PDF purchase orders found in the database." }]);
      } else {
        setDisplay(d => [...d, { type: "po-analysis", report }]);
      }
    } catch (err) {
      const msg = err.message;
      const friendly = msg === "429"
        ? "Oops — hit the rate limit analyzing POs. Give it a moment and try again."
        : `Oops — PO analysis failed (${msg}).`;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setPoLoading(false);
    }
  }, [loading, vizLoading, poLoading]);

  const handleInventoryStatus = useCallback(async () => {
    if (loading || poLoading || invLoading) return;
    setInvLoading(true);
    setDisplay(d => [...d, { type: "user", text: "Inventory Status" }]);
    try {
      const data = await fetchInventoryStatus();
      setDisplay(d => [...d, { type: "inventory-status", data }]);
    } catch (err) {
      const msg = err.message;
      const friendly = msg === "429"
        ? "Oops — hit the rate limit pulling inventory. Give it a moment and try again."
        : `Oops — inventory status failed (${msg}).`;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setInvLoading(false);
    }
  }, [loading, poLoading, invLoading]);

  const handleGenerateReport = useCallback(async () => {
    if (reportLoading) return;
    setReportLoading(true);
    setDisplay(d => [...d, { type: "user", text: "Generate Report" }]);

    try {
      // Fetch all data sources in parallel
      const [vizData, twoWeeksData, poData] = await Promise.all([
        fetchVisualization(),
        fetchTwoWeeksData(),
        fetchPOAnalysis(),
      ]);

      // Build a data snapshot from already-fetched vizData for the summary
      const statusCounts = vizData.chartData.map(d => `${d.status}: ${d.count}`).join(", ");
      const topVendors = vizData.vendorData.slice(0, 4).map(d => `${d.vendor} (${d.count})`).join(", ");
      const timelineProjects = (twoWeeksData.projects || [])
        .filter(p => p.shippingEnd || p.targetDate)
        .slice(0, 6)
        .map(p => `${p.name} (target: ${p.targetDate || p.shippingEnd})`)
        .join(", ") || "none";
      const poProjectNames = (poData.projects || []).map(p => p.projectName).join(", ") || "none";

      const summaryContext = `Today is ${new Date().toLocaleDateString("en-US",{weekday:"long",year:"numeric",month:"long",day:"numeric"})}.

Active project status breakdown: ${statusCounts || "none"}.
Top vendors by active projects: ${topVendors || "none"}.
Projects with upcoming shipping/target dates in next 30 days: ${timelineProjects}.
Projects with purchase orders attached: ${poProjectNames}.`;

      const summaryRes = await fetch(ANTHROPIC_API, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: MODEL,
          max_tokens: 512,
          messages: [{
            role: "user",
            content: `You are a production manager. Based on the following live data snapshot, write a concise weekly summary (3–5 sentences, plain text, no bullets or headers):

${summaryContext}`,
          }],
        }),
      });
      const summaryData = await summaryRes.json();
      console.log("[Report summary stop_reason]", summaryData.stop_reason, summaryData.content?.[0]?.type);
      const weekSummary = (summaryData.content || [])
        .filter(b => b.type === "text")
        .map(b => b.text)
        .join("") || "Summary unavailable.";

      const generatedAt = new Date().toLocaleDateString("en-US", {
        weekday: "long", year: "numeric", month: "long", day: "numeric",
      });

      setDisplay(d => [...d, {
        type: "report",
        vizData, twoWeeksData, poData, weekSummary, generatedAt,
      }]);
    } catch (err) {
      const msg = err.message;
      const friendly = msg === "429"
        ? "Hit the rate limit generating the report. Give it a moment and try again."
        : `Report generation failed: ${msg}`;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setReportLoading(false);
    }
  }, [reportLoading]);


  // Close menu on outside click
  React.useEffect(() => {
    if (!menuOpen) return;
    const handler = (e) => {
      if (menuRef.current && !menuRef.current.contains(e.target)) setMenuOpen(false);
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [menuOpen]);

  const handleOpenNewProject = () => {
    setMenuOpen(false);
    setNpForm({
      name: "", projectType: "", status: "Design", vendor: "", quantity: "", priority: "",
      startDate: new Date().toISOString().split("T")[0],
      creativeLockedDate: "", engineeringCompleteDate: "", finalProofDate: "",
      productionStart: "", productionEnd: "",
      shippingStart: "", shippingEnd: "", targetDate: "",
      market: "", riskStatus: "", nextAction: "",
      vendorsToQuote: "", risksDependencies: "", notes: "",
    });
    setNpPoFiles([]);
    setNpStep("form");
    setActiveTab('new-project');
  };

  // Upload a single PO file to Notion, update npPoFiles entry
  const uploadPoFile = async (index) => {
    const file = npPoFiles[index];
    if (!file || file.status === "uploaded" || file.status === "uploading") return;
    setNpPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "uploading" } : f));
    try {
      const res = await fetch(`${WORKER_URL}/upload-po`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ filename: file.name, mimeType: file.mimeType, base64: file.base64 }),
      });
      const data = await res.json();
      if (!res.ok || data.error) throw new Error(JSON.stringify(data.error));
      setNpPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "uploaded", id: data.id } : f));
    } catch (e) {
      setNpPoFiles(fs => fs.map((f, i) => i === index ? { ...f, status: "error", error: e.message } : f));
    }
  };

  const handlePoFilePick = async (e) => {
    const files = Array.from(e.target.files || []);
    e.target.value = ""; // allow re-picking same file
    const newEntries = [];
    for (const file of files) {
      const base64 = await new Promise((res, rej) => {
        const reader = new FileReader();
        reader.onload = () => res(reader.result.split(",")[1]);
        reader.onerror = rej;
        reader.readAsDataURL(file);
      });
      newEntries.push({ name: file.name, mimeType: file.type || "application/pdf", base64, status: "pending", id: null });
    }
    setNpPoFiles(fs => {
      const updated = [...fs, ...newEntries];
      // Kick off uploads for the new entries
      const startIdx = fs.length;
      newEntries.forEach((_, i) => {
        const idx = startIdx + i;
        setTimeout(() => uploadPoFile(idx), 0);
      });
      return updated;
    });
  };

    const handleSubmitNewProject = () => {
    setActiveTab("chat");
    const f = npForm;

    // Build notes from fields with no Notion home
    const notesParts = [];
    if (f.projectType)            notesParts.push(`Project Type: ${f.projectType}`);
    if (f.engineeringCompleteDate) notesParts.push(`Engineering Complete (vendor): ${f.engineeringCompleteDate}`);
    if (f.finalProofDate)         notesParts.push(`Final Proof Approved: ${f.finalProofDate}`);
    if (f.market)                 notesParts.push(`Market / Warehouse: ${f.market}`);
    if (f.riskStatus)             notesParts.push(`Risk Status: ${f.riskStatus}`);
    if (f.nextAction)             notesParts.push(`Next Action / Owner: ${f.nextAction}`);
    if (f.vendorsToQuote)         notesParts.push(`Vendors to Quote: ${f.vendorsToQuote}`);
    if (f.risksDependencies)      notesParts.push(`Risks / Dependencies: ${f.risksDependencies}`);
    if (f.notes)                  notesParts.push(f.notes);
    const combinedNotes = notesParts.join("\n");

    const lines = [`I want to create a new project with the following details:`];
    if (f.name)           lines.push(`- Project Name: ${f.name}`);
    if (f.startDate)      lines.push(`- Start Date: ${f.startDate}`);
    if (f.status)         lines.push(`- Status: ${f.status}`);
    if (f.priority)       lines.push(`- Priority: ${f.priority}`);
    if (f.vendor)         lines.push(`- Vendor: ${f.vendor}`);
    if (f.quantity)       lines.push(`- Quantity: ${f.quantity}`);
    if (f.creativeLockedDate) lines.push(`- Design Timeline End (Creative Locked): ${f.creativeLockedDate}`);
    if (f.productionStart || f.productionEnd) lines.push(`- Production Timeline: ${f.productionStart || "?"}${f.productionEnd ? " → " + f.productionEnd : ""}`);
    if (f.shippingStart || f.shippingEnd) lines.push(`- Shipping Timeline: ${f.shippingStart || "?"}${f.shippingEnd ? " → " + f.shippingEnd : ""}`);
    if (f.targetDate)     lines.push(`- Target In-Hands Date: ${f.targetDate}`);
    if (combinedNotes)    lines.push(`- Notes: ${combinedNotes}`);

    const uploadedFiles = npPoFiles.filter(f => f.status === "uploaded" && f.id);
    const pendingFiles  = npPoFiles.filter(f => f.status !== "uploaded" && f.status !== "error");
    if (uploadedFiles.length > 0) {
      lines.push(`- PO Files to attach (already uploaded — use these file_upload IDs in the POs property):`);
      uploadedFiles.forEach(f => lines.push(`  • ${f.name} → file_upload ID: ${f.id}`));
      lines.push(`  When creating the page, set the "POs" files property to include all of these using type "file_upload".`);
    }
    if (pendingFiles.length > 0) {
      lines.push(`- Note: ${pendingFiles.length} PO file(s) are still uploading — I'll resubmit once they finish.`);
    }

    lines.push(
      "\nPlease do the following:\n" +
      "1. Ask me any follow-up questions that would help you understand this project better — things like SKU, specific market context, urgency, dependencies on other projects, or anything else relevant.\n" +
      "2. Use my answers to enrich the Notes field so you have full context for future queries.\n" +
      "3. Once we've covered any gaps, confirm the full entry details with me before writing to Notion." +
      (uploadedFiles.length > 0 ? "\n4. When writing to Notion, attach the PO files listed above to the POs property using their file_upload IDs." : "")
    );

    submit(lines.join("\n"));

    // Reset form for next use, pre-filling today's date
    setNpForm({
      name: "", projectType: "", status: "Design", vendor: "", quantity: "", priority: "",
      startDate: new Date().toISOString().split("T")[0],
      creativeLockedDate: "", engineeringCompleteDate: "", finalProofDate: "",
      productionStart: "", productionEnd: "",
      shippingStart: "", shippingEnd: "", targetDate: "",
      market: "", riskStatus: "", nextAction: "",
      vendorsToQuote: "", risksDependencies: "", notes: "",
    });
    setNpPoFiles([]);
    setNpStep("form");
  };

  const handleDirectSubmit = async () => {
    const f = npForm;
    setNpSubmitting(true);
    try {
      // Build notes from fields with no dedicated Notion property
      const notesParts = [];
      if (f.projectType)            notesParts.push(`Project Type: ${f.projectType}`);
      if (f.vendor)                 notesParts.push(`Vendor: ${f.vendor}`);
      if (f.engineeringCompleteDate) notesParts.push(`Engineering Complete (vendor): ${f.engineeringCompleteDate}`);
      if (f.finalProofDate)         notesParts.push(`Final Proof Approved: ${f.finalProofDate}`);
      if (f.market)                 notesParts.push(`Market / Warehouse: ${f.market}`);
      if (f.riskStatus)             notesParts.push(`Risk Status: ${f.riskStatus}`);
      if (f.nextAction)             notesParts.push(`Next Action / Owner: ${f.nextAction}`);
      if (f.vendorsToQuote)         notesParts.push(`Vendors to Quote: ${f.vendorsToQuote}`);
      if (f.risksDependencies)      notesParts.push(`Risks / Dependencies: ${f.risksDependencies}`);
      if (f.notes)                  notesParts.push(f.notes);

      const properties = {
        "Project Name": { title: [{ text: { content: f.name } }] },
      };
      if (f.status) properties["Status"] = { select: { name: f.status } };
      if (f.priority) properties["Priority"] = { select: { name: f.priority } };
      if (f.quantity) properties["Quantity"] = { number: Number(f.quantity) || null };
      if (notesParts.length) properties["Notes"] = { rich_text: [{ text: { content: notesParts.join("\n") } }] };

      // Date fields
      const setDate = (prop, start, end) => {
        if (start) properties[prop] = { date: { start, end: end || null } };
      };
      setDate("Design Timeline", f.startDate, f.creativeLockedDate);
      setDate("Production Timeline", f.productionStart, f.productionEnd);
      setDate("Shipping Timeline", f.shippingStart, f.shippingEnd);
      setDate("Target In-Hands Date", f.targetDate);

      // Attach uploaded PO files
      const uploadedFiles = npPoFiles.filter(pf => pf.status === "uploaded" && pf.id);
      if (uploadedFiles.length > 0) {
        properties["POs"] = { files: uploadedFiles.map(pf => ({ type: "file_upload", file_upload: { id: pf.id }, name: pf.name })) };
      }

      const res = await fetch(`${WORKER_URL}/page`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ parent: { database_id: DB.projects }, properties }),
      });
      if (!res.ok) throw new Error(`${res.status} ${res.statusText}`);

      // Switch to chat with a confirmation message
      setActiveTab("chat");
      setDisplay(d => [...d, { type: "assistant", text: `Project **${f.name}** has been created in Notion and will appear in All Projects on next refresh.` }]);

      // Reset form
      setNpForm({
        name: "", projectType: "", status: "Design", vendor: "", quantity: "", priority: "",
        startDate: new Date().toISOString().split("T")[0],
        creativeLockedDate: "", engineeringCompleteDate: "", finalProofDate: "",
        productionStart: "", productionEnd: "",
        shippingStart: "", shippingEnd: "", targetDate: "",
        market: "", riskStatus: "", nextAction: "",
        vendorsToQuote: "", risksDependencies: "", notes: "",
      });
      setNpPoFiles([]);
      setNpStep("form");
    } catch (err) {
      setDisplay(d => [...d, { type: "assistant", text: `Failed to create project: ${err.message}` }]);
      setActiveTab("chat");
    } finally {
      setNpSubmitting(false);
    }
  };

  const handleKey = (e) => {
    if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); submit(); }
  };

  const handleInput = (e) => {
    setInput(e.target.value);
    const ta = e.target;
    ta.style.height = "22px";
    ta.style.height = Math.min(ta.scrollHeight, 160) + "px";
  };

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        html, body, #root { height: 100%; background: ${C.dark}; }
        /* Touch-friendly scrollbar */
        ::-webkit-scrollbar { width: 4px; height: 4px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: #444; border-radius: 2px; }
        /* Mobile viewport - prevent tap highlight, improve touch */
        @media (max-width: 640px) {
          * { -webkit-tap-highlight-color: transparent; }
          button { touch-action: manipulation; }
          input, select, textarea { font-size: 16px !important; } /* prevent iOS zoom */
        }
        /* Tablet improvements */
        @media (max-width: 1024px) {
          button { min-height: 36px; }
        }
        @keyframes blink  { 0%,100%{opacity:1} 50%{opacity:0.3} }
        @keyframes spin   { to { transform: rotate(360deg) } }
        @keyframes bounce { 0%,80%,100%{transform:translateY(0)} 40%{transform:translateY(-4px)} }
        @keyframes fadeUp { from{opacity:0;transform:translateY(6px)} to{opacity:1;transform:translateY(0)} }
        @keyframes diamondWave {
          /* ── loop 1: gentle, easy ── */
          0%    { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          6%    { transform: translateY(-10px) rotate(-14deg)  scale(1.14); opacity: 0.95; }
          13%   { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          20%   { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          /* ── loop 2: bigger, punchy double-bounce ── */
          27%   { transform: translateY(-16px) rotate(18deg)   scale(1.28); opacity: 1;    }
          32%   { transform: translateY(-4px)  rotate(-6deg)   scale(1.06); opacity: 0.7;  }
          37%   { transform: translateY(-12px) rotate(10deg)   scale(1.18); opacity: 0.92; }
          43%   { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          55%   { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          /* ── loop 3: quick flick ── */
          60%   { transform: translateY(-9px)  rotate(12deg)   scale(1.12); opacity: 0.9;  }
          65%   { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
          /* long rest */
          100%  { transform: translateY(0px)   rotate(0deg)    scale(1);    opacity: 0.45; }
        }
        @keyframes morphShape {
          /* mirrors diamondWave timing exactly — circle at rest, diamond at peaks */
          0%    { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          6%    { d: path('M 8,2 C 8,2 14,8 14,8 C 14,8 8,14 8,14 C 8,14 2,8 2,8 C 2,8 8,2 8,2 Z'); }   /* peak loop 1   */
          13%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          20%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          27%   { d: path('M 8,2 C 8,2 14,8 14,8 C 14,8 8,14 8,14 C 8,14 2,8 2,8 C 2,8 8,2 8,2 Z'); }   /* peak loop 2   */
          32%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }   /* mid-dip       */
          37%   { d: path('M 8,2 C 8,2 14,8 14,8 C 14,8 8,14 8,14 C 8,14 2,8 2,8 C 2,8 8,2 8,2 Z'); }   /* bounce peak   */
          43%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          55%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          60%   { d: path('M 8,2 C 8,2 14,8 14,8 C 14,8 8,14 8,14 C 8,14 2,8 2,8 C 2,8 8,2 8,2 Z'); }   /* peak loop 3   */
          65%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
          100%  { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z');  }
        }
        .msg-in { animation: fadeUp 0.18s ease forwards; }
        textarea::placeholder { color: ${C.darkMuted}; }

        @keyframes coordMorph {
          0%   { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z'); }
          33%  { d: path('M 8,2 C 8,2 14,8 14,8 C 14,8 8,14 8,14 C 8,14 2,8 2,8 C 2,8 8,2 8,2 Z'); }
          66%  { d: path('M 8,2 C 8,2 14,14 14,14 C 14,14 2,14 2,14 C 2,14 8,2 8,2 C 8,2 8,2 8,2 Z'); }
          100% { d: path('M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z'); }
        }
        @keyframes coordPulse {
          0%,100% { opacity: 0.75; transform: scale(1);    }
          50%     { opacity: 1;    transform: scale(1.18); }
        }

        /* ── Wasabi: section-characteristic animations (March 2026) ── */
        @keyframes slideLeft {
          from { opacity: 0; transform: translateX(-10px); }
          to   { opacity: 1; transform: translateX(0); }
        }
        @keyframes slideRight {
          from { opacity: 0; transform: translateX(10px); }
          to   { opacity: 1; transform: translateX(0); }
        }
        @keyframes scaleIn {
          from { opacity: 0; transform: scale(0.96); }
          to   { opacity: 1; transform: scale(1); }
        }
        @keyframes orbit {
          from { transform: rotate(0deg) translateX(16px) rotate(0deg); }
          to   { transform: rotate(360deg) translateX(16px) rotate(-360deg); }
        }
        @keyframes rowReveal {
          from { opacity: 0; transform: translateY(4px); }
          to   { opacity: 1; transform: translateY(0); }
        }
      `}</style>

      <div style={S.app}>

        {/* ── Keyframe animations ── */}
        <style>{`
          @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;500;600;700&display=swap');
          @keyframes sidebarSlide { from { transform: translateX(-100%); } to { transform: translateX(0); } }
          @keyframes navDrop { from { opacity: 0; transform: translateY(-6px) scale(0.97); } to { opacity: 1; transform: translateY(0) scale(1); } }
          @keyframes drawerSlide { from { transform: translateX(100%); opacity: 0; } to { transform: translateX(0); opacity: 1; } }
          @keyframes drawerFade  { from { opacity: 0; } to { opacity: 1; } }
          .cw-nav-item:hover { background: rgba(125,193,67,0.12) !important; }
          .cw-sub-item:hover { background: rgba(125,193,67,0.10) !important; }
          .cw-pill-btn { transition: box-shadow 0.12s, transform 0.08s, background 0.12s; }
          .cw-pill-btn:active { transform: translateY(1px) !important; }
        `}</style>

        {/* ── Header ── */}
        <header style={{
          flexShrink: 0, height: 54, background: C.dark,
          borderBottom: `1px solid ${C.edgeLine}`,
          display: "flex", alignItems: "center",
          padding: isMobile ? "0 14px" : "0 24px",
          position: "relative", zIndex: 200,

        }}>
          {/* Left: Wordmark only */}
          <div style={{ display: "flex", alignItems: "center", flex: "0 0 auto" }}>
            <span style={{ fontFamily: "'Outfit',sans-serif", fontSize: 15, fontWeight: 700,
              letterSpacing: "0.06em", textTransform: "uppercase", color: C.darkText }}>
              {isMobile ? "CW" : "Wasabi"}
            </span>
          </div>

          {/* Center: Section nav pill */}
          {(() => {
            const NAV_SECTIONS = [
              { id: "pm",          label: "Project Manager",   glyph: "pm" },
              { id: "inventory",   label: "Inventory Manager", glyph: "inventory" },
              { id: "design",      label: "Design Manager",    glyph: "design" },
              { id: "archive",     label: "Archive",           glyph: "archive" },
              { id: "system",      label: "System Manager",    glyph: "system" },
            ];

            // SVG glyphs — diamond variants per section
            const NavGlyph = ({ type, size = 14, color = "currentColor" }) => {
              const s = size, h = s / 2;
              if (type === "pm") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill={color}>
                  <path d="M8 1L15 8L8 15L1 8Z"/>
                </svg>
              );
              if (type === "inventory") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill="none" stroke={color} strokeWidth="1.5">
                  <path d="M8 1L15 8L8 15L1 8Z"/>
                  <path d="M8 4.5L11.5 8L8 11.5L4.5 8Z"/>
                </svg>
              );
              if (type === "design") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill="none" stroke={color} strokeWidth="1.5">
                  <path d="M8 1L15 8L8 15L1 8Z"/>
                </svg>
              );
              if (type === "coordinator") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill={color}>
                  <path d="M8 1L15 8L8 15L1 8Z" opacity="0.35"/>
                  <circle cx="8" cy="8" r="3"/>
                </svg>
              );
              if (type === "archive") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill={color}>
                  <path d="M8 1L15 8L8 15L1 8Z"/>
                  <line x1="5" y1="8" x2="11" y2="8" stroke={C.dark} strokeWidth="1.5"/>
                </svg>
              );
              if (type === "system") return (
                <svg width={s} height={s} viewBox="0 0 16 16" fill="none" stroke={color} strokeWidth="1.4">
                  <path d="M8 1L15 8L8 15L1 8Z"/>
                  <path d="M8 4L12 8L8 12L4 8Z"/>
                  <circle cx="8" cy="8" r="1.5" fill={color}/>
                </svg>
              );
              return <svg width={s} height={s} viewBox="0 0 16 16"><path d="M8 1L15 8L8 15L1 8Z" fill={color}/></svg>;
            };

            const curSec = NAV_SECTIONS.find(s => s.id === appSection) || NAV_SECTIONS[0];
            return (
              <div style={{ position: "absolute", left: "50%", transform: "translateX(-50%)" }}>
                {/* Current section pill */}
                <button
                  ref={navPillRef}
                  className="cw-pill-btn"
                  onClick={() => setNavDropOpen(o => !o)}
                  style={{
                    display: "flex", alignItems: "center", gap: 9,
                    background: C.darkSurf2,
                    border: `1px solid ${C.darkBorder}`,
                    borderRadius: 999, padding: "7px 18px 7px 14px",
                    cursor: "pointer", outline: "none", userSelect: "none",

                  }}
                  onMouseEnter={e => { e.currentTarget.style.background = C.darkSurf2; e.currentTarget.style.borderColor = C.darkMuted; }}
                  onMouseLeave={e => { e.currentTarget.style.background = C.darkSurf2; e.currentTarget.style.borderColor = C.darkBorder; }}
                >
                  <NavGlyph type={curSec.glyph} size={14} color={C.accent} />
                  <span style={{ fontFamily: "'Outfit',sans-serif", fontSize: 13, fontWeight: 500, color: C.darkText, letterSpacing: "0.02em", whiteSpace: "nowrap" }}>
                    {curSec.label}
                  </span>
                  <svg width="10" height="6" viewBox="0 0 10 6" fill="none" style={{ marginLeft: 2, transition: "transform 0.15s", transform: navDropOpen ? "rotate(180deg)" : "rotate(0deg)" }}>
                    <path d="M1 1L5 5L9 1" stroke={C.darkMuted} strokeWidth="1.5" strokeLinecap="round"/>
                  </svg>
                </button>

                {/* Dropdown */}
                {navDropOpen && (
                  <>
                    <div onClick={() => setNavDropOpen(false)} style={{ position: "fixed", inset: 0, zIndex: 299 }} />
                    <div style={{
                      position: "absolute", top: "calc(100% + 8px)", left: "50%",
                      transform: "translateX(-50%)",
                      background: "#2D2D2D", borderRadius: 16,
                      border: "1px solid #333",
                      boxShadow: "0 8px 32px rgba(0,0,0,0.18), 0 2px 8px rgba(0,0,0,0.10)",
                      minWidth: 220, overflow: "hidden",
                      zIndex: 300,
                      animation: "navDrop 0.18s cubic-bezier(0.16,1,0.3,1)",
                    }}>
                      {/* Thin wasabi gradient top edge */}
                      <div style={{ height: 3, background: `linear-gradient(90deg, ${C.dark}, ${C.accent}, ${C.dark})` }} />
                      <div style={{ padding: "6px 0 8px" }}>
                        {NAV_SECTIONS.map(sec => {
                          const isActive = appSection === sec.id;
                          return (
                            <button
                              key={sec.id}
                              className="cw-nav-item"
                              onClick={() => { setAppSection(sec.id); setNavDropOpen(false); }}
                              style={{
                                width: "100%", border: "none", cursor: "pointer", outline: "none",
                                display: "flex", alignItems: "center", gap: 12,
                                padding: "10px 18px", textAlign: "left",
                                background: isActive ? C.accent + "18" : "transparent",
                                transition: "background 0.1s",
                              }}
                            >
                              <NavGlyph type={sec.glyph} size={14} color={isActive ? C.accent : "#888"} />
                              <span style={{
                                fontFamily: "'Outfit',sans-serif", fontSize: 13,
                                fontWeight: isActive ? 600 : 400,
                                color: isActive ? C.accent : "#E8E8E8",
                                letterSpacing: "0.01em",
                              }}>{sec.label}</span>
                              {isActive && (
                                <div style={{ marginLeft: "auto", width: 6, height: 6, borderRadius: "50%", background: C.accent, flexShrink: 0 }} />
                              )}
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  </>
                )}
              </div>
            );
          })()}

          {/* Right: Live + inbox */}
          <div style={{ display: "flex", alignItems: "center", gap: 14, marginLeft: "auto" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
              <div style={{ width: 6, height: 6, borderRadius: "50%", background: C.accent, boxShadow: `0 0 6px ${C.accent}` }} />
              {!isMobile && <span style={{ fontFamily: "'Outfit',sans-serif", fontSize: 11, fontWeight: 500, letterSpacing: "0.1em", textTransform: "uppercase", color: C.darkMuted }}>Live</span>}
            </div>
          </div>
        </header>

        {/* ── Body: sidebar + content ── */}
        <div style={{ flex: 1, display: "flex", overflow: "hidden", position: "relative" }}>

          {/* ── Assistant Agent drawer — pushes content rightward ── */}
          {inboxOpen && (
            <NotificationsInbox
              onClose={() => { setInboxOpen(false); setInboxUnread(0); }}
              onMount={fn => { inboxRefreshRef.current = fn; }}
              mono={FONT}
              C={C}
              notionOk={notionOk}
              isThinking={loading}
              inboxUnread={inboxUnread}
            />
          )}

          {/* ── Left Sidebar ── */}
          {(() => {
            const SIDEBAR_W  = sidebarCollapsed ? 48 : 220;
            const SUBNAV = {
              pm:          [{ id: "calendar", label: "Calendar" }, { id: "table", label: "All Projects" }, { id: "vendors", label: "Vendors" }, { id: "new-project", label: "New Project" }, { id: "chat", label: "Chat" }],
              inventory:   [{ id: "inventory", label: "Inventory" }, { id: "analysis", label: "Analysis" }],
              design:      [{ id: "file-directory", label: "File Directory" }, { id: "design-projects", label: "Design Projects" }],
              archive:     [],
              system:      [{ id: "automations", label: "Automations" }, { id: "overview", label: "Overview" }, { id: "agents", label: "Agent Config" }, { id: "databases", label: "Databases" }, { id: "chat", label: "System Chat" }],
            };
            const SECTION_GLYPHS = {
              pm: { d: "M8 1L15 8L8 15L1 8Z", fill: true },
              inventory: null,
              design: null,
              coordinator: null,
              archive: null,
              system: null,
            };

            const getSubTab = () => ({ pm: activeTab, inventory: invTab, design: designTab, system: sysPanel }[appSection] || null);
            const setSubTab = (tab) => {
              if (appSection === "pm") {
                setActiveTab(tab);
                if (tab === "timeline" && !timelineData && !timelineLoading) {
                  setTimelineLoading(true);
                  fetchTimelineData().then(async d => {
                    setTimelineData(d); setTimelineLoading(false);
                    const cm = await fetchCommentMap(d); setCommentMap(cm);
                  }).catch(() => setTimelineLoading(false));
                }
              }
              if (appSection === "inventory") { setInvTab(tab); if (tab === "analysis") window.dispatchEvent(new CustomEvent("cowork-analysis-load")); }
              if (appSection === "design") setDesignTab(tab);
              if (appSection === "system") setSysPanel(tab);
            };

            const subItems = SUBNAV[appSection] || [];
            const curSub = getSubTab();

            // Sub-item glyph — small diamond dot
            const SubGlyph = ({ active }) => (
              <svg width="8" height="8" viewBox="0 0 8 8" fill={active ? C.accent : C.darkBorder} style={{ flexShrink: 0, transition: "fill 0.12s" }}>
                <path d="M4 0L8 4L4 8L0 4Z"/>
              </svg>
            );

            return (
              <div style={{
                width: SIDEBAR_W, flexShrink: 0,
                background: C.dark,
                borderRight: `1px solid ${C.edgeLine}`,
                display: isMobile ? "none" : "flex",
                flexDirection: "column",
                transition: "width 0.25s cubic-bezier(0.4,0,0.2,1)",
                position: "relative",
                boxShadow: "2px 0 8px rgba(0,0,0,0.2)",
                overflow: "hidden",
              }}>
                {/* Section label header */}
                {!sidebarCollapsed && (
                  <div style={{ padding: "18px 20px 12px", borderBottom: `1px solid ${C.darkBorder}`, flexShrink: 0 }}>
                    <span style={{ fontFamily: "'Outfit',sans-serif", fontSize: 10, fontWeight: 600, letterSpacing: "0.2em", textTransform: "uppercase", color: C.darkMuted }}>
                      {{ pm: "Project Manager", inventory: "Inventory Manager", design: "Design Manager", archive: "Archive", system: "System Manager" }[appSection]}
                    </span>
                  </div>
                )}
                {sidebarCollapsed && <div style={{ height: 49, borderBottom: `1px solid ${C.darkBorder}`, flexShrink: 0 }} />}

                {/* Sub-nav items */}
                <div style={{ flex: 1, overflowY: "auto", paddingTop: 8, paddingBottom: 48 }}>
                  {subItems.length === 0 && !sidebarCollapsed && (
                    <div style={{ padding: "16px 20px", fontFamily: "'Outfit',sans-serif", fontSize: 11, color: C.darkBorder, letterSpacing: "0.04em" }}>No sub-views</div>
                  )}
                  {subItems.map(item => {
                    const isActive = curSub === item.id;
                    return (
                      <button
                        key={item.id}
                        className="cw-sub-item cw-pill-btn"
                        onClick={() => setSubTab(item.id)}
                        title={sidebarCollapsed ? item.label : undefined}
                        style={{
                          width: sidebarCollapsed ? "100%" : "calc(100% - 16px)",
                          margin: sidebarCollapsed ? "0" : "1px 8px",
                          border: "none", cursor: "pointer", outline: "none",
                          display: "flex", alignItems: "center",
                          gap: sidebarCollapsed ? 0 : 10,
                          justifyContent: sidebarCollapsed ? "center" : "flex-start",
                          padding: sidebarCollapsed ? "13px 0" : "10px 14px",
                          borderRadius: sidebarCollapsed ? 0 : 10,
                          background: isActive ? (sidebarCollapsed ? C.darkSurf2 : `${C.accent}18`) : "transparent",
                          borderLeft: !sidebarCollapsed && isActive ? `3px solid ${C.accent}` : !sidebarCollapsed ? "3px solid transparent" : "none",
                          transition: "all 0.12s",
                                                  }}
                      >
                        <SubGlyph active={isActive} />
                        {!sidebarCollapsed && (
                          <span style={{
                            fontFamily: "'Outfit',sans-serif", fontSize: 13, fontWeight: isActive ? 600 : 400,
                            color: isActive ? C.accent : C.darkText,
                            letterSpacing: "0.01em", whiteSpace: "nowrap",
                            transition: "color 0.12s",
                          }}>{item.label}</span>
                        )}
                        {isActive && !sidebarCollapsed && (
                          <div style={{ marginLeft: "auto", width: 5, height: 5, borderRadius: "50%", background: C.accent, flexShrink: 0, boxShadow: `0 0 4px ${C.accent}` }} />
                        )}
                      </button>
                    );
                  })}
                </div>

                {/* ── Assistant Agent — bottom of sidebar ── */}
                <div style={{
                  flexShrink: 0,
                  borderTop: `1px solid ${C.darkBorder}`,
                  padding: sidebarCollapsed ? "12px 0" : "10px 16px",
                  display: "flex",
                  alignItems: "center",
                  justifyContent: sidebarCollapsed ? "center" : "flex-start",
                  overflow: "hidden",
                  transition: "padding 0.25s",
                  minHeight: 52,
                }}>
                  {!inboxOpen && (
                    <InboxCharacter
                      unreadCount={inboxUnread}
                      isOpen={false}
                      notionOk={notionOk}
                      collapsed={sidebarCollapsed}
                      onClick={() => setInboxOpen(o => !o)}
                      isThinking={loading}
                    />
                  )}
                </div>

                {/* Collapse toggle tab — right edge */}
                <button
                  onClick={() => setSidebarCollapsed(c => !c)}
                  title={sidebarCollapsed ? "Expand sidebar" : "Collapse sidebar"}
                  style={{
                    position: "absolute", top: "50%", right: -12,
                    transform: "translateY(-50%)",
                    width: 22, height: 44,
                    background: C.darkSurf2,
                    border: `1px solid ${C.darkBorder}`,
                    borderRadius: "0 8px 8px 0",
                    display: "flex", alignItems: "center", justifyContent: "center",
                    cursor: "pointer", outline: "none", zIndex: 10,
                                        transition: "background 0.12s",
                  }}
                  onMouseEnter={e => e.currentTarget.style.background = C.darkSurf2}
                  onMouseLeave={e => e.currentTarget.style.background = C.darkSurf2}
                >
                  <svg width="8" height="12" viewBox="0 0 8 12" fill="none">
                    <path d={sidebarCollapsed ? "M2 2L6 6L2 10" : "M6 2L2 6L6 10"} stroke={C.darkMuted} strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round"/>
                  </svg>
                </button>
              </div>
            );
          })()}

          {/* ── Thin gradient bridge line between sidebar and content ── */}
          {!inboxOpen && <div style={{
            position: "absolute", left: sidebarCollapsed ? 48 : 220, top: 0, bottom: 0, width: 1, zIndex: 1, pointerEvents: "none",
            background: `linear-gradient(180deg, ${C.edgeLine}00 0%, ${C.edgeLine} 30%, ${C.accent}44 60%, ${C.edgeLine} 85%, ${C.edgeLine}00 100%)`,
            transition: "left 0.25s cubic-bezier(0.4,0,0.2,1)",
          }} />}

          {/* ── Main content area ── */}
          <div style={{ flex: 1, display: "flex", flexDirection: "column", overflow: "hidden", minWidth: 0 }}>

        {appSection === "pm" && <>


        {/* ── Chat Tab ── */}
        <div style={{ display: activeTab === "chat" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0 }}>
        <div style={{ ...S.messages, padding: isMobile ? "16px 0 8px" : "32px 0 16px" }}>

          {/* Welcome + preset prompts */}
          {display.length === 0 && (
            <div style={S.welcome}>
              <div style={{ display: "flex", alignItems: "center", gap: 18, marginBottom: 44 }}>
                {[
                  { delay: "0.00s", dur: "8.55s" },
                  { delay: "0.28s", dur: "9.00s" },
                  { delay: "0.56s", dur: "9.45s" },
                ].map(({ delay, dur }, i) => (
                  <span key={i} style={{
                    display: "inline-block",
                    width: 14, height: 14,
                    animation: `diamondWave ${dur} cubic-bezier(0.45, 0.05, 0.55, 0.95) ${delay} infinite`,
                    transformOrigin: "center center",
                  }}>
                    <svg width="14" height="14" viewBox="0 0 16 16" overflow="visible">
                      <path
                        fill={C.accent}
                        style={{
                          animation: `morphShape ${dur} cubic-bezier(0.45, 0.05, 0.55, 0.95) ${delay} infinite`,
                        }}
                      />
                    </svg>
                  </span>
                ))}
              </div>
              <div style={{ fontFamily: FONT, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: "#888", marginBottom: 12 }}>Project Manager</div>
              <div style={{ fontFamily: FONT, fontSize: 13, color: "#AAA", lineHeight: 1.8, letterSpacing: "0.02em", maxWidth: 380, textAlign: "center", marginBottom: 32 }}>Knows every project in your pipeline. Ask about statuses, deadlines, vendors, or anything in production — and get charts and timelines when it helps.</div>
              <div style={S.presets}>
                {PRESET_PROMPTS.map((p, i) => (
                  <button
                    key={i}
                    style={S.presetBtn(hovered === i, !!(p.visualize || p.visualizeMonth || p.visualizeTwoWeeks), false)}
                    onMouseEnter={() => setHovered(i)}
                    onMouseLeave={() => setHovered(null)}
                    disabled={loading || vizLoading || monthLoading || twoWeeksLoading || poLoading || reportLoading}
                    onClick={() => p.visualize ? handleVisualize() : p.visualizeMonth ? handleVisualizeMonth() : p.visualizeTwoWeeks ? handleVisualizeTwoWeeks() : p.analyzePOs ? handleAnalyzePOs() : p.inventoryStatus ? handleInventoryStatus() : p.generateReport ? handleGenerateReport() : submit(p.prompt)}
                  >
                    {p.label}
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Chat messages */}
          {display.map((msg, i) => (
            <div key={i} className="msg-in" style={S.msgOuter(msg.type === "user", isMobile)}>
              <div style={S.msgInner(msg.type === "user", isMobile)}>
                {(msg.type === "assistant" || msg.type === "choices" || msg.type === "chart" || msg.type === "month" || msg.type === "twoweeks" || msg.type === "po-analysis" || msg.type === "report") && (
                  <div style={S.avatarWrap}>PM</div>
                )}
                {msg.type === "user" && (
                  <div style={S.bubbleUser}>{msg.text}</div>
                )}
                {msg.type === "assistant" && (
                  <div style={S.bubbleAssistant}>{renderMarkdown(msg.text)}</div>
                )}
                {msg.type === "choices" && (
                  <div style={S.bubbleAssistant}>
                    <ChoiceMessage
                      choices={msg.items}
                      selected={choiceSelections[i] ?? null}
                      onSelect={(choiceIdx, choiceText) => handleChoiceSelect(i, choiceIdx, choiceText)}
                    />
                  </div>
                )}
                {msg.type === "chart" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8 }}>
                    <div style={{ fontSize: 11, letterSpacing: "0.2em", color: "#888",
                      textTransform: "uppercase", marginBottom: 16 }}>
                      ACTIVE PROJECTS — STATUS BREAKDOWN
                    </div>
                    <PieChart chartData={msg.chartData} total={msg.total} />
                    <div style={{ height: 1, background: "#333", margin: "24px 0 20px" }} />
                    <div style={{ fontSize: 11, letterSpacing: "0.2em", color: "#888",
                      textTransform: "uppercase", marginBottom: 16 }}>
                      PROJECTS BY VENDOR
                    </div>
                    <VendorBar vendorData={msg.vendorData} />
                    <ProjectBubbles projectsList={msg.projectsList} />
                  </div>
                )}
                {msg.type === "month" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8, maxWidth: "100%" }}>
                    <MonthCalendar projects={msg.projects} />
                  </div>
                )}
                {msg.type === "twoweeks" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8, maxWidth: "100%" }}>
                    <TwoWeekCalendar projects={msg.projects} />
                  </div>
                )}
                {msg.type === "po-analysis" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8 }}>
                    <POAnalysisReport report={msg.report} />
                  </div>
                )}
                {msg.type === "inventory-status" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8 }}>
                    <InventoryStatusReport data={msg.data} />
                  </div>
                )}
                {msg.type === "report" && (
                  <div style={{ ...S.bubbleAssistant, paddingTop: 8, maxWidth: "100%" }}>
                    <ReportView
                      vizData={msg.vizData}
                      twoWeeksData={msg.twoWeeksData}
                      poData={msg.poData}
                      weekSummary={msg.weekSummary}
                      generatedAt={msg.generatedAt}
                    />
                  </div>
                )}
              </div>
            </div>
          ))}

          {/* Tool activity */}
          {(activeTool || poLoading || reportLoading || invLoading || vizLoading || monthLoading || twoWeeksLoading) && (
            <div style={S.toolOuter}>
              <div style={{ ...S.toolInner }}>
                <span style={S.toolTag}>
                  <span style={S.spinnerSpan}>&#9675;</span>
                  {reportLoading ? "generating report"
                    : poLoading ? "analyzing pos"
                    : invLoading ? "loading inventory"
                    : vizLoading ? "loading chart"
                    : monthLoading ? "loading calendar"
                    : twoWeeksLoading ? "loading schedule"
                    : activeTool}
                </span>
              </div>
            </div>
          )}

          {/* Thinking */}
          {loading && !activeTool && (
            <div style={S.toolOuter}>
              <div style={{ ...S.toolInner }}>
                <span style={S.toolTag}>
                  <span style={S.spinnerSpan}>&#9675;</span>
                  thinking
                </span>
              </div>
            </div>
          )}

          {/* Stop button — sits directly below the thinking/tool indicator */}
          {(loading || poLoading || reportLoading || invLoading || vizLoading || monthLoading || twoWeeksLoading) && (
            <div style={{ display: "flex", justifyContent: "center", padding: "4px 24px 0" }}>
              <div style={{ width: "100%", maxWidth: 680, paddingLeft: 40 }}>
                <button
                  onClick={() => { abortRef.current = true; abortControllerRef.current?.abort(); }}
                  style={{
                    background: "transparent", border: `1px solid ${C.orangeDim}`, color: C.orangeDim,
                    fontFamily: FONT,
                    fontSize: 11,
                    padding: "7px 16px", cursor: "pointer", borderRadius: 6,
                    display: "inline-flex", alignItems: "center", gap: 6,
                  }}
                >
                  <span style={{ fontSize: 11 }}>&#9632;</span> stop
                </button>
              </div>
            </div>
          )}

          <div ref={bottomRef} />
        </div>

        {/* ── Input ── */}
        <div style={S.inputArea}>
          <div style={S.inputWrap}>
            <div style={{ display: "flex", gap: 10, alignItems: "center", justifyContent: "center", width: "100%" }}>
              {/* Attachment badge — pill above the input */}
              {(attachment || attachLoading) && (
                <div style={{ marginBottom: 8, display: "flex", justifyContent: "center" }}>
                  {attachment && (
                    <div style={{
                      display: "flex", alignItems: "center", gap: 6,
                      padding: "5px 14px", background: C.dark, borderRadius: 999,
                      fontFamily: FONT, maxWidth: 360,
                    }}>
                      <span style={{ fontSize: 12 }}>{attachment.type === "pdf" ? "📄" : "📊"}</span>
                      <span style={{ fontSize: 11, letterSpacing: "0.1em", color: C.darkText,
                        textTransform: "uppercase", flex: 1, overflow: "hidden",
                        textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                        {attachment.name}
                      </span>
                      <button
                        onClick={() => { setAttachment(null); if (fileRef.current) fileRef.current.value = ""; }}
                        style={{ background: "none", border: "none", cursor: "pointer",
                          color: C.darkMuted, fontSize: 14, lineHeight: 1, padding: "0 2px" }}>
                        ×
                      </button>
                    </div>
                  )}
                  {attachLoading && !attachment && (
                    <span style={{ fontSize: 11, letterSpacing: "0.12em", color: C.accent, textTransform: "uppercase" }}>Reading file…</span>
                  )}
                </div>
              )}
              <div style={{ ...S.inputBox, flex: 1 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, width: "100%" }}>
                  {/* Hidden file input */}
                  <input
                    ref={fileRef}
                    type="file"
                    accept=".pdf,.csv,.txt,.tsv,.md,.json,.xlsx,.xls,.xlsm,.docx,.doc"
                    style={{ display: "none" }}
                    onChange={async (e) => {
                      const file = e.target.files && e.target.files[0];
                      if (!file) return;
                      setAttachLoading(true);
                      const result = await parseAttachment(file);
                      setAttachLoading(false);
                      if (result.error) {
                        setDisplay(d => [...d, { type: "assistant", text: "Cannot attach file: " + result.error }]);
                      } else {
                        setAttachment(result);
                      }
                    }}
                  />
                  {/* Paperclip button */}
                  <button
                    onClick={() => fileRef.current && fileRef.current.click()}
                    disabled={loading || attachLoading}
                    title="Attach file (PDF, CSV, Excel, Word)"
                    style={{
                      background: "none", border: "none", cursor: loading ? "default" : "pointer",
                      color: C.accent,
                      fontSize: 16, lineHeight: 1, padding: "0 2px",
                      flexShrink: 0, alignSelf: "center",
                      opacity: loading || attachLoading ? 0.4 : 1,
                      transition: "color 0.15s",
                    }}
                  >
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                      <path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/>
                    </svg>
                  </button>
                  <textarea
                    ref={taRef}
                    style={{ ...S.textarea, flex: 1 }}
                    value={input}
                    onChange={handleInput}
                    onKeyDown={handleKey}
                    placeholder="Ask about projects, create entries, update statuses…"
                    rows={1}
                    disabled={loading}
                  />
                  <button
                    style={S.sendBtn((!!input.trim() || !!attachment) && !loading)}
                    onClick={() => submit()}
                    disabled={(!input.trim() && !attachment) || loading}
                  >
                    ↑
                  </button>
                </div>
              </div>

              {/* Plus button + floating menu */}
              <div ref={menuRef} style={{ position: "relative", flexShrink: 0 }}>
                {/* Floating menu — opens upward */}
                {menuOpen && (
                  <div style={{
                    position: "absolute", bottom: 46, right: -50,
                    background: "#1E1E1E", border: "1px solid #333",
                    boxShadow: "0 8px 32px rgba(0,0,0,0.5)",
                    display: "flex", flexDirection: "column",
                    minWidth: 240, zIndex: 100,
                  }}>
                    {/* New Project — filled orange */}
                    <button
                      style={{
                        padding: "11px 18px", border: "none",
                        borderBottom: "1px solid #333",
                        background: C.accent, textAlign: "left",
                        fontFamily: FONT,
                        fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase",
                        color: "#fff", cursor: "pointer", transition: "background 0.12s",
                        display: "flex", alignItems: "center", gap: 8,
                      }}
                      onMouseEnter={e => e.currentTarget.style.background = C.accentDim}
                      onMouseLeave={e => e.currentTarget.style.background = C.accent}
                      onClick={() => { setMenuOpen(false); handleOpenNewProject(); }}
                    >
                      <span style={{ fontSize: 15, lineHeight: 1 }}>+</span> NEW PROJECT
                    </button>

                    {PRESET_PROMPTS.map((p, i) => {
                      const isFilled   = false;
                      const isOrange   = p.visualize || p.visualizeMonth || p.visualizeTwoWeeks;
                      const isLast     = i === PRESET_PROMPTS.length - 1;
                      return (
                        <button
                          key={i}
                          style={{
                            padding: "11px 18px",
                            border: "none",
                            borderBottom: isLast ? "none" : "1px solid #333",
                            background: isFilled ? C.accent : "transparent",
                            textAlign: "left",
                            fontFamily: FONT,
                            fontSize: 10, letterSpacing: "0.12em", textTransform: "uppercase",
                            color: isFilled ? "#fff" : isOrange ? C.accent : "#AAA",
                            cursor: "pointer", transition: "background 0.12s",
                          }}
                          onMouseEnter={e => {
                            e.currentTarget.style.background = isFilled ? C.accentDim : "#252525";
                          }}
                          onMouseLeave={e => {
                            e.currentTarget.style.background = isFilled ? C.accent : "transparent";
                          }}
                          onClick={() => {
                            setMenuOpen(false);
                            if (p.visualize) handleVisualize();
                            else if (p.visualizeMonth) handleVisualizeMonth();
                            else if (p.visualizeTwoWeeks) handleVisualizeTwoWeeks();

                            else submit(p.prompt);
                          }}
                        >
                          {p.label}
                        </button>
                      );
                    })}
                  </div>
                )}

                {/* Plus / X toggle button */}
                <button
                  style={{
                    width: 36, height: 36, border: "none", borderRadius: "50%",
                    background: menuOpen ? C.accentDim : C.accent, color: "#fff",
                    display: "flex", alignItems: "center", justifyContent: "center",
                    cursor: "pointer", transition: "all 0.15s", outline: "none",
                    fontSize: 20, lineHeight: 1,
                  }}
                  onMouseEnter={e => e.currentTarget.style.background = C.accentDim}
                  onMouseLeave={e => e.currentTarget.style.background = menuOpen ? C.accentDim : C.accent}
                  onClick={() => setMenuOpen(o => !o)}
                  title="Quick actions"
                >
                  {menuOpen ? "×" : "+"}
                </button>
              </div>
              {/* Refresh / reset button */}
              <button
                onClick={() => window.location.reload()}
                title="Reset session"
                style={{
                  width: 36, height: 36, border: "none", borderRadius: "50%",
                  background: C.accent, color: "#fff",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  cursor: "pointer", transition: "background 0.15s", outline: "none",
                  fontFamily: FONT,
                  fontSize: 12, fontWeight: 700, letterSpacing: "0.05em", flexShrink: 0,
                }}
                onMouseEnter={e => e.currentTarget.style.background = C.accentDim}
                onMouseLeave={e => e.currentTarget.style.background = C.accent}
              >
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
                  <polyline points="1 4 1 10 7 10"/>
                  <path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"/>
                </svg>
              </button>
            </div>
            <div style={S.hint}>Enter to send · Shift+Enter for new line</div>
          </div>
        </div>

        </div>{/* end chat tab */}

      {/* ── New Project Tab ── */}
        <div style={{
          display: activeTab === "new-project" ? "flex" : "none",
          flex: 1, overflowY: "auto", justifyContent: "center",
          padding: "32px 24px",
          background: "#1E1E1E",
        }}>
          <div style={{
            background: "#2D2D2D", width: 520, maxWidth: "100%",
            padding: "28px 32px",
            border: `1px solid #363636`,
            borderRadius: 12,
            alignSelf: "flex-start",
          }}>

            {/* Header */}
            <div style={{ marginBottom: 24 }}>
              <div style={{ fontSize: 11, letterSpacing: "0.18em", color: "#888",
                textTransform: "uppercase", marginBottom: 4 }}>Production Manager</div>
              <div style={{ fontSize: 16, fontWeight: 600, color: "#E8E8E8",
                letterSpacing: "0.04em", textTransform: "uppercase" }}>New Project</div>
            </div>

            {/* ── Section helpers ── */}
            {(() => {
              const field = (label, key, type = "text", placeholder = "") => (
                <div key={key} style={{ marginBottom: 16 }}>
                  <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                    textTransform: "uppercase", color: "#888", marginBottom: 6 }}>{label}</label>
                  <input type={type} value={npForm[key]}
                    onChange={e => setNpForm(f => ({ ...f, [key]: e.target.value }))}
                    placeholder={placeholder}
                    style={{ width: "100%", boxSizing: "border-box", padding: "9px 12px",
                      border: `1px solid #333`, background: "#2A2A2A", color: "#E8E8E8",
                      fontFamily: FONT, fontSize: 12, outline: "none",
                      borderRadius: 6 }}
                  />
                </div>
              );
              const dateField = (label, key) => (
                <div style={{ flex: 1, marginBottom: isMobile ? 14 : 0 }}>
                  <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                    textTransform: "uppercase", color: "#888", marginBottom: 6 }}>{label}</label>
                  <input type="date" value={npForm[key]}
                    onChange={e => setNpForm(f => ({ ...f, [key]: e.target.value }))}
                    style={{ width: "100%", boxSizing: "border-box", padding: "8px 10px",
                      border: `1px solid #333`, background: "#2A2A2A", color: "#E8E8E8",
                      fontFamily: FONT, fontSize: 12, outline: "none",
                      borderRadius: 6 }}
                  />
                </div>
              );
              const sectionLabel = (txt) => (
                <div style={{ fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase",
                  color: C.accent, borderBottom: `1px solid #333`, paddingBottom: 7,
                  marginBottom: 16, marginTop: 8 }}>{txt}</div>
              );
              return (
                <>
                  {sectionLabel("Project Info")}

                  {field("Project Name *", "name", "text", "e.g. DSP-TOMBSTONES")}

                  {/* Type */}
                  <div style={{ marginBottom: 16 }}>
                    <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                      textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Project Type</label>
                    <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                      {["Packaging","Labels","Merchandising","Sales Resources","Swag"].map(t => (
                        <button key={t} onClick={() => setNpForm(f => ({ ...f, projectType: f.projectType === t ? "" : t }))}
                          style={{
                            padding: "7px 12px", border: `1px solid ${npForm.projectType === t ? C.accent : "#444"}`,
                            background: npForm.projectType === t ? C.accent : "transparent",
                            color: npForm.projectType === t ? "#fff" : "#AAA",
                            fontFamily: FONT,
                            fontSize: 11, borderRadius: 6,
                            cursor: "pointer", transition: "all 0.1s",
                          }}>{t}</button>
                      ))}
                    </div>
                  </div>

                  {/* Status + Priority */}
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 16 }}>
                    <div style={{ flex: 1 }}>
                      <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                        textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Status *</label>
                      <select value={npForm.status} onChange={e => setNpForm(f => ({ ...f, status: e.target.value }))}
                        style={{ width: "100%", padding: "9px 12px", border: `1px solid #333`,
                          background: "#2A2A2A", color: "#E8E8E8",
                          fontFamily: FONT, fontSize: 12, outline: "none",
                          borderRadius: 6 }}>
                        {["Design","Waiting on Deposit","Waiting on Vendor","Awaiting PO","In Production","Quality Check","Shipping"].map(s => (
                          <option key={s} value={s}>{s}</option>
                        ))}
                      </select>
                    </div>
                    <div style={{ flex: 1 }}>
                      <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                        textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Priority</label>
                      <select value={npForm.priority} onChange={e => setNpForm(f => ({ ...f, priority: e.target.value }))}
                        style={{ width: "100%", padding: "9px 12px", border: `1px solid #333`,
                          background: "#2A2A2A", color: "#E8E8E8",
                          fontFamily: FONT, fontSize: 12, outline: "none",
                          borderRadius: 6 }}>
                        <option value="">—</option>
                        {["High","Medium","Low"].map(s => <option key={s} value={s}>{s}</option>)}
                      </select>
                    </div>
                  </div>

                  {/* Vendor + Quantity */}
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    <div style={{ flex: 1 }}>{field("Vendor", "vendor", "text", "e.g. Treeform")}</div>
                    <div style={{ flex: 1 }}>{field("Quantity", "quantity", "number", "e.g. 5000")}</div>
                  </div>

                  {/* Market + Risk Status */}
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    <div style={{ flex: 1 }}>{field("Market / Warehouse", "market", "text", "e.g. MN, OR")}</div>
                    <div style={{ flex: 1 }}>
                      <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                        textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Risk Status</label>
                      <div style={{ display: "flex", gap: 6 }}>
                        {[["Green",C.green],["Yellow","#C8A800"],["Red",C.orangeDim]].map(([s, c]) => (
                          <button key={s} onClick={() => setNpForm(f => ({ ...f, riskStatus: f.riskStatus === s ? "" : s }))}
                            style={{
                              flex: 1, padding: "9px 0", border: `1px solid ${npForm.riskStatus === s ? c : "#444"}`,
                              background: npForm.riskStatus === s ? c : "transparent",
                              color: npForm.riskStatus === s ? "#fff" : "#AAA",
                              fontFamily: FONT,
                              fontSize: 11, borderRadius: 6, cursor: "pointer", transition: "all 0.1s",
                            }}>{s}</button>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* Start Date */}
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 16 }}>
                    <div style={{ flex: 1, marginBottom: isMobile ? 14 : 0 }}>
                      <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                        textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Start Date</label>
                      <input type="date" value={npForm.startDate}
                        onChange={e => setNpForm(f => ({ ...f, startDate: e.target.value }))}
                        style={{ width: "100%", boxSizing: "border-box", padding: "8px 10px",
                          border: `1px solid #333`, background: "#2A2A2A", color: "#E8E8E8",
                          fontFamily: FONT, fontSize: 12, outline: "none",
                          borderRadius: 6 }}
                      />
                    </div>
                    <div style={{ flex: 1 }} />
                  </div>

                  {sectionLabel("Milestones")}

                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    {dateField("Creative Locked (design end)", "creativeLockedDate")}
                    {dateField("Engineering Complete (vendor)", "engineeringCompleteDate")}
                  </div>
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    {dateField("Final Proof Approved", "finalProofDate")}
                    {dateField("Production Start", "productionStart")}
                  </div>
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    {dateField("Production End", "productionEnd")}
                    {dateField("Shipping Start", "shippingStart")}
                  </div>
                  <div style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 0 : 14, marginBottom: 14 }}>
                    {dateField("Shipping End", "shippingEnd")}
                    <div style={{ flex: 1 }}>
                      <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                        textTransform: "uppercase", color: `${npForm.targetDate ? "#888" : C.accent}`, marginBottom: 6 }}>
                        Target In-Hands Date *
                      </label>
                      <input type="date" value={npForm.targetDate}
                        onChange={e => setNpForm(f => ({ ...f, targetDate: e.target.value }))}
                        style={{ width: "100%", boxSizing: "border-box", padding: "8px 10px",
                          border: `1px solid ${npForm.targetDate ? "#333" : C.accent}`,
                          background: "#2A2A2A", color: "#E8E8E8",
                          fontFamily: FONT, fontSize: 12, outline: "none" }}
                      />
                    </div>
                  </div>

                  {sectionLabel("Purchase Orders")}

                  {/* PO file upload */}
                  <div style={{ marginBottom: 14 }}>
                    <div style={{
                      border: `1.5px dashed ${npPoFiles.length > 0 ? C.accent : "#444"}`,
                      padding: "14px 16px", cursor: "pointer",
                      display: "flex", alignItems: "center", gap: 10,
                      transition: "border-color 0.15s", borderRadius: 6,
                      background: npPoFiles.length > 0 ? "rgba(125,193,67,0.08)" : "#252525",
                    }}
                      onClick={() => document.getElementById("po-file-input").click()}
                      onDragOver={e => { e.preventDefault(); e.currentTarget.style.borderColor = C.accent; }}
                      onDragLeave={e => { e.currentTarget.style.borderColor = npPoFiles.length > 0 ? C.accent : "#444"; }}
                      onDrop={e => {
                        e.preventDefault();
                        e.currentTarget.style.borderColor = npPoFiles.length > 0 ? C.accent : "#444";
                        const fakeEv = { target: { files: e.dataTransfer.files, value: "" } };
                        handlePoFilePick(fakeEv);
                      }}
                    >
                      <svg width="18" height="18" viewBox="0 0 24 24" fill="none"
                        stroke={npPoFiles.length > 0 ? C.accent : "#888"} strokeWidth="1.5">
                        <path d="M12 16V8m0-4l4 4M12 4L8 8"/><path d="M20 16v2a2 2 0 01-2 2H6a2 2 0 01-2-2v-2"/>
                        <rect x="3" y="3" width="18" height="18" rx="2" opacity="0"/>
                      </svg>
                      <div>
                        <div style={{ fontSize: 10, color: npPoFiles.length > 0 ? C.accent : "#888",
                          letterSpacing: "0.1em", textTransform: "uppercase", marginBottom: 2 }}>
                          {npPoFiles.length > 0 ? `${npPoFiles.length} file${npPoFiles.length > 1 ? "s" : ""} added` : "Attach PO files"}
                        </div>
                        <div style={{ fontSize: 10, color: "#666", letterSpacing: "0.08em" }}>
                          PDF or CSV · click or drag & drop · uploads directly to Notion
                        </div>
                      </div>
                      <input id="po-file-input" type="file" accept=".pdf,.csv"
                        multiple style={{ display: "none" }} onChange={handlePoFilePick} />
                    </div>

                    {/* File list */}
                    {npPoFiles.length > 0 && (
                      <div style={{ marginTop: 8, display: "flex", flexDirection: "column", gap: 4 }}>
                        {npPoFiles.map((f, i) => (
                          <div key={i} style={{
                            display: "flex", alignItems: "center", justifyContent: "space-between",
                            padding: "6px 10px", background: "#252525", border: `1px solid #333`,
                            borderRadius: 4,
                          }}>
                            <div style={{ display: "flex", alignItems: "center", gap: 8, minWidth: 0 }}>
                              <span style={{ fontSize: 12, flexShrink: 0 }}>
                                {f.name.endsWith(".pdf") ? "📄" : "📊"}
                              </span>
                              <span style={{ fontSize: 10, color: "#E8E8E8", letterSpacing: "0.03em",
                                overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                                {f.name}
                              </span>
                            </div>
                            <div style={{ display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
                              {/* Status badge */}
                              <span style={{
                                fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase",
                                color: f.status === "uploaded" ? C.green
                                     : f.status === "error"    ? C.orangeDim
                                     : f.status === "uploading" ? C.accent
                                     : "#888",
                                fontWeight: 600,
                              }}>
                                {f.status === "uploaded"  ? "✓ Ready"
                                : f.status === "error"    ? "✗ Failed"
                                : f.status === "uploading" ? "↑ Uploading…"
                                : "Pending"}
                              </span>
                              {/* Retry if error */}
                              {f.status === "error" && (
                                <button onClick={() => uploadPoFile(i)} style={{
                                  fontSize: 10, background: "none", border: `1px solid #444`,
                                  color: "#AAA", cursor: "pointer", padding: "3px 7px",
                                  fontFamily: FONT, borderRadius: 6,
                                }}>Retry</button>
                              )}
                              {/* Remove */}
                              <button onClick={() => setNpPoFiles(fs => fs.filter((_, j) => j !== i))}
                                style={{ background: "none", border: "none", cursor: "pointer",
                                  color: "#888", fontSize: 14, lineHeight: 1, padding: "0 2px" }}>×</button>
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>

                  {sectionLabel("Context & Risks")}

                  {field("Next Action / Owner", "nextAction", "text", "e.g. Send proof to Trevor / Graham")}
                  {field("Vendors to Quote (2–3)", "vendorsToQuote", "text", "e.g. Treeform, Precision Graphics, ...")}

                  <div style={{ marginBottom: 14 }}>
                    <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                      textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Risks / Dependencies</label>
                    <textarea value={npForm.risksDependencies}
                      onChange={e => setNpForm(f => ({ ...f, risksDependencies: e.target.value }))}
                      placeholder="Any blockers, dependencies on other projects, compliance requirements…"
                      rows={2}
                      style={{ width: "100%", boxSizing: "border-box", padding: "8px 12px",
                        border: `1px solid #333`, background: "#2A2A2A", color: "#E8E8E8",
                        fontFamily: FONT,
                        fontSize: 11, outline: "none", resize: "vertical", borderRadius: 6 }}
                    />
                  </div>

                  <div style={{ marginBottom: 24 }}>
                    <label style={{ display: "block", fontSize: 11, letterSpacing: "0.12em",
                      textTransform: "uppercase", color: "#888", marginBottom: 6 }}>Additional Notes</label>
                    <textarea value={npForm.notes}
                      onChange={e => setNpForm(f => ({ ...f, notes: e.target.value }))}
                      placeholder="Any other context…"
                      rows={2}
                      style={{ width: "100%", boxSizing: "border-box", padding: "9px 12px",
                        border: `1px solid #333`, background: "#2A2A2A", color: "#E8E8E8",
                        fontFamily: FONT,
                        fontSize: 12, outline: "none", resize: "vertical", borderRadius: 6 }}
                    />
                  </div>
                </>
              );
            })()}

            {/* Footer */}
            <div style={{ display: "flex", justifyContent: "flex-end", gap: 10 }}>
              <button
                onClick={() => setActiveTab("chat")}
                style={{
                  padding: "11px 22px", border: `1px solid #444`,
                  background: "transparent", color: "#AAA", cursor: "pointer",
                  fontFamily: FONT, fontSize: 12, fontWeight: 500, borderRadius: RADIUS.md,
                }}
              >Cancel</button>
              <button
                disabled={!npForm.name.trim() || !npForm.targetDate || npSubmitting}
                onClick={handleSubmitNewProject}
                style={{
                  padding: "11px 22px", border: `1px solid #444`,
                  background: "transparent",
                  color: (npForm.name.trim() && npForm.targetDate) ? "#AAA" : "#666",
                  cursor: (npForm.name.trim() && npForm.targetDate && !npSubmitting) ? "pointer" : "default",
                  fontFamily: FONT, fontSize: 12, fontWeight: 500, borderRadius: RADIUS.md,
                  transition: "all 0.15s",
                }}
              >
                Review with PM
              </button>
              <button
                disabled={!npForm.name.trim() || !npForm.targetDate || npSubmitting}
                onClick={handleDirectSubmit}
                style={{
                  padding: "11px 22px", border: "none",
                  background: (npForm.name.trim() && npForm.targetDate && !npSubmitting) ? C.accent : "#444",
                  color: "#fff", cursor: (npForm.name.trim() && npForm.targetDate && !npSubmitting) ? "pointer" : "default",
                  fontFamily: FONT, fontSize: 12, fontWeight: 500, borderRadius: RADIUS.md,
                  transition: "background 0.15s", opacity: npSubmitting ? 0.6 : 1,
                }}
              >
                {npSubmitting ? "Submitting…" : "Submit →"}
              </button>
            </div>
          </div>
        </div>

      {/* ── Floating + button ── */}
          <button
            onClick={handleOpenNewProject}
            title="New Project"
            style={{
              position: "fixed", bottom: 32, right: 32,
              width: 52, height: 52, borderRadius: "50%",
              background: C.accent, color: "#fff", border: "none",
              display: "flex", alignItems: "center", justifyContent: "center",
              fontSize: 26, lineHeight: 1, cursor: "pointer",
              boxShadow: "0 4px 16px rgba(0,0,0,0.18)",
              transition: "background 0.15s, transform 0.15s",
              zIndex: 50, outline: "none",
            }}
            onMouseEnter={e => { e.currentTarget.style.background = C.accentDim; e.currentTarget.style.transform = "scale(1.08)"; }}
            onMouseLeave={e => { e.currentTarget.style.background = C.accent; e.currentTarget.style.transform = "scale(1)"; }}
          >+</button>

          {/* Tooltip label */}
          <div style={{
            position: "fixed", bottom: 37, right: 92,
            background: C.dark, color: "#fff",
            fontSize: 10, letterSpacing: "0.18em", textTransform: "uppercase",
            padding: "5px 10px", pointerEvents: "none",
            zIndex: 50, whiteSpace: "nowrap",
          }}>New Project</div>

      {/* ── Calendar Tab — default PM view, Timeline nested inside ── */}
      <div style={{ display: activeTab === "calendar" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0, overflow: "hidden" }}>
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
          <div style={{ display: "flex", padding: "0 16px", borderBottom: "1px solid #333", flexShrink: 0, background: "#1A1A1A" }}>
            {[{ id: "calendar", label: "Calendar" }, { id: "timeline", label: "Timeline" }].map(t => (
              <button key={t.id} onClick={() => {
                setCalSub(t.id);
                if (t.id === "timeline" && !timelineData && !timelineLoading) {
                  setTimelineLoading(true);
                  fetchTimelineData().then(async d => {
                    setTimelineData(d); setTimelineLoading(false);
                    const cm = await fetchCommentMap(d); setCommentMap(cm);
                  }).catch(() => setTimelineLoading(false));
                }
              }} style={{
                padding: "8px 16px", border: "none", background: "transparent", cursor: "pointer",
                fontFamily: FONT, fontSize: 10,
                letterSpacing: "0.12em", textTransform: "uppercase",
                color: calSub === t.id ? C.accent : "#888",
                borderBottom: calSub === t.id ? `2px solid ${C.accent}` : "2px solid transparent",
                transition: "color 0.12s, border-color 0.12s", marginBottom: -1,
              }}>{t.label}</button>
            ))}
          </div>
          <div style={{ display: calSub === "calendar" ? "flex" : "none", flex: 1, minHeight: 0, overflow: "hidden" }}>
            <CalendarTab />
          </div>
          <div style={{ display: calSub === "timeline" ? "flex" : "none", flex: 1, overflow: "hidden", background: "#1E1E1E", position: "relative" }}>
            <TimelineView
              events={timelineData} loading={timelineLoading} commentMap={commentMap}
              onSelectProject={setSelectedProject}
              onRefresh={() => {
                setTimelineData(null); setCommentMap({}); setTimelineLoading(true);
                fetchTimelineData().then(async d => {
                  setTimelineData(d); setTimelineLoading(false);
                  const cm = await fetchCommentMap(d); setCommentMap(cm);
                }).catch(() => setTimelineLoading(false));
              }}
            />
          </div>
        </div>
      </div>

      {/* ── Vendors Tab ── */}
      <div style={{ display: activeTab === "vendors" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0, overflow: "hidden" }}>
        <VendorCRM vendorTab={vendorTab} setVendorTab={setVendorTab} />
      </div>

      {/* ── Table Tab ── */}
      <ProjectTableView
        active={activeTab === "table"}
        onSelectProject={setSelectedProject}
      />

      {/* ── Project Modal ── */}
      {selectedProject && (
        <ProjectModal
          project={selectedProject}
          onClose={() => setSelectedProject(null)}
          onCommentPosted={(pageId, freshComments) => {
            setCommentMap(prev => ({ ...prev, [pageId]: freshComments }));
            // Update selected project's comment list live
            setSelectedProject(prev => prev ? { ...prev, comments: freshComments } : null);
          }}
        />
      )}

        </> /* end appSection === "pm" */}

        {/* ── Sections always mounted; CSS display toggle preserves chat/state across navigation ── */}

        {/* ── Inventory Section ── */}
        <div style={{ display: appSection === "inventory" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0 }}>
          <InventoryManager skuVersion={skuVersion} onMutate={() => setSkuVersion(v => v + 1)} invTab={invTab} setInvTab={setInvTab} />
        </div>

        {/* ── Design Section ── */}
        <div style={{ display: appSection === "design" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0 }}>
          <DesignManager skuVersion={skuVersion} onMutate={() => setSkuVersion(v => v + 1)} designTab={designTab} setDesignTab={setDesignTab} />
        </div>

        {/* ── Archive Section ── */}
        <div style={{ display: appSection === "archive" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0 }}>
          <ArchivePage />
        </div>

        {/* ── System Section ── */}
        <div style={{ display: appSection === "system" ? "flex" : "none", flex: 1, flexDirection: "column", minHeight: 0 }}>
          <SystemManager agentConfig={agentConfig} onAgentConfigChange={() => { if (typeof invalidateAgentConfig === "function") invalidateAgentConfig(); }} activePanel={sysPanel} setActivePanel={setSysPanel} />
        </div>

          </div>{/* end main content area */}
        </div>{/* end body row (sidebar + content) */}

      </div>{/* end S.app */}



    </>
  );
}

// ─── SYSTEM MANAGER ────────────────────────────────────────────────────────────
const SYSTEM_TOOLS = [
  {
    name: "list_agent_configs",
    description: "List all blocks in the Agent Config database with full content included — sections, keys, notes, and prompt content. Use this as your ONLY call to review configs. Do NOT follow up with get_agent_config for each result — the content is already here.",
    input_schema: { type: "object", properties: {} },
  },
  {
    name: "get_agent_config",
    description: "Get the full content of a specific Agent Config block by page ID.",
    input_schema: {
      type: "object",
      properties: { page_id: { type: "string", description: "The Notion page ID of the config block" } },
      required: ["page_id"],
    },
  },
  {
    name: "update_agent_config",
    description: "Update the content of an Agent Config block. Always show the user the proposed change and get confirmation before calling this.",
    input_schema: {
      type: "object",
      properties: {
        page_id: { type: "string" },
        content: { type: "string", description: "New prompt content for this block" },
        notes:   { type: "string", description: "Optional: update the human notes for this block" },
        active:  { type: "boolean", description: "Optional: enable or disable this block" },
      },
      required: ["page_id", "content"],
    },
  },
  {
    name: "create_agent_config",
    description: "Create a new Agent Config block. Use when the user wants to add new context or behavioral rules. Always confirm before creating.",
    input_schema: {
      type: "object",
      properties: {
        key:     { type: "string" },
        section: { type: "string", enum: ["shared", "pm", "design", "inventory", "coordinator", "global"] },
        content: { type: "string" },
        notes:   { type: "string" },
        order:   { type: "number" },
      },
      required: ["key", "section", "content"],
    },
  },
  {
    name: "query_database",
    description: "Query any Notion database for diagnostic purposes. Use to check rules, automation logs, notifications, or any data needed for troubleshooting.",
    input_schema: {
      type: "object",
      properties: {
        database_id: { type: "string" },
        filter: { type: "object" },
      },
      required: ["database_id"],
    },
  },
];

async function callSystemTool(toolName, toolInput) {
  const wf = async (url, opts = {}) => {
    const r = await fetch(url, opts);
    return r.json().catch(() => ({ error: `HTTP ${r.status}` }));
  };

  if (toolName === "list_agent_configs") {
    try {
      const results = await queryAll(DB.agentConfig);
      return { results: results.map(p => ({
        id: p.id,
        key: p.properties?.Name?.title?.[0]?.plain_text || "",
        section: p.properties?.Section?.select?.name || "",
        active: p.properties?.Active?.checkbox ?? false,
        notes: p.properties?.Notes?.rich_text?.[0]?.plain_text || "",
        content: p.properties?.Content?.rich_text?.map(r => r.plain_text).join("") || "",
      })), count: results.length };
    } catch(e) {
      const msg = e.message || "";
      if (msg.includes("404") || msg.includes("not_found")) {
        return { error: "PERMISSIONS: The Worker's Notion integration does not have access to the Agent Config database (" + DB.agentConfig + "). Fix: open that database in Notion → ··· → Connections → add the Worker integration. This same issue likely affects all dynamic agent prompts — they are currently running on static fallbacks." };
      }
      return { error: msg };
    }
  }
  if (toolName === "get_agent_config") {
    const page = await wf(`${WORKER_URL}/page/${toolInput.page_id}`);
    const blocks = await wf(`${WORKER_URL}/blocks/${toolInput.page_id}`);
    return { page, blocks };
  }
  if (toolName === "update_agent_config") {
    const props = { Content: { rich_text: [{ text: { content: toolInput.content.slice(0, 2000) } }] } };
    if (toolInput.notes !== undefined) props.Notes = { rich_text: [{ text: { content: toolInput.notes } }] };
    if (toolInput.active !== undefined) props.Active = { checkbox: toolInput.active };
    return wf(`${WORKER_URL}/page/${toolInput.page_id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ properties: props }),
    });
  }
  if (toolName === "create_agent_config") {
    const props = {
      Name:    { title: [{ text: { content: toolInput.key } }] },
      Section: { select: { name: toolInput.section } },
      Content: { rich_text: [{ text: { content: toolInput.content.slice(0, 2000) } }] },
      Active:  { checkbox: true },
    };
    if (toolInput.notes) props.Notes = { rich_text: [{ text: { content: toolInput.notes } }] };
    if (toolInput.order !== undefined) props.Order = { number: toolInput.order };
    return wf(`${WORKER_URL}/page`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ parent: { database_id: DB.agentConfig }, properties: props }),
    });
  }
  if (toolName === "query_database") {
    try {
      const results = await queryAll(toolInput.database_id, toolInput.filter);
      return { results, count: results.length };
    } catch(e) {
      const msg = e.message || "";
      if (msg.includes("404") || msg.includes("not_found")) {
        return { error: "PERMISSIONS: The Worker Notion integration cannot access database " + toolInput.database_id + ". Go to that database in Notion → ··· → Connections → add the Worker integration." };
      }
      return { error: msg };
    }
  }
  return { error: `Unknown system tool: ${toolName}` };
}

function SystemManager({ agentConfig, onAgentConfigChange, activePanel, setActivePanel }) {
  const mono = FONT;
  const D = {
    bg:      "#111110",
    surface: "#1A1A18",
    surf2:   "#222220",
    surf3:   "#2A2A28",
    border:  "#333330",
    border2: "#444440",
    text:    "#F0EDE8",
    textMid: "#B0ADA8",
    muted:   "#666660",
    accent:     "#8FCC55",      // wasabi green — brighter for dark bg
    accentDim:  "#6EAA40",
    accentPale: "#8FCC5520",
    green:      "#3A8A4A",
    red:        "#C04040",
    amber:      "#C87820",
  };

  const { useState: us, useEffect: ue, useCallback: uc, useRef: ur, useMemo: um } = React;

  // ── Settings panel state ────────────────────────────────────────────────────
  // activePanel / setActivePanel received as props from App
  const [configBlocks, setConfigBlocks] = us(null);
  const [configLoading, setConfigLoading] = us(false);
  const [editingBlock, setEditingBlock] = us(null);
  const [editContent, setEditContent] = us("");
  const [editNotes, setEditNotes] = us("");
  const [savingBlock, setSavingBlock] = us(false);
  const [saveMsg, setSaveMsg] = us(null);
  const [filterSection, setFilterSection] = us("all");
  // ── Agent panel state ──────────────────────────────────────────────────────
  const [selectedNode, setSelectedNode] = us(null); // {type:"core"|"sub"|"new", ...data}
  const [expandedBlocks, setExpandedBlocks] = us(new Set());
  const [subForm, setSubForm] = us({ name:"", notes:"", model:"claude-haiku-4-5", databases:[], tools:[], prompt:"" });
  const [savingSubAgent, setSavingSubAgent] = us(false);
  const [subSaveMsg, setSubSaveMsg] = us(null);
  const [editSubForm, setEditSubForm] = us(null); // populated when editing existing sub-agent
  const [deletingSubAgent, setDeletingSubAgent] = us(false);

  // ── Chat state ──────────────────────────────────────────────────────────────
  const [display, setDisplay] = us([]);
  const [input, setInput] = us("");
  const [loading, setLoading] = us(false);
  const [activeTool, setActiveTool] = us(null);
  const abortRef = ur(false);
  const abortCtrlRef = ur(null);
  const bottomRef = ur(null);
  const inputRef = ur(null);
  const { w: winW } = useWindowSize();
  const isMobile = winW < BP.mobile;
  const isTablet = winW < BP.tablet;

  ue(() => { bottomRef.current?.scrollIntoView({ behavior: "smooth" }); }, [display, loading]);

  // Load agent config blocks
  const loadConfig = uc(async () => {
    setConfigLoading(true);
    try {
      const results = await queryAll(DB.agentConfig);
      setConfigBlocks(results.map(p => ({
        id: p.id,
        key: p.properties?.Name?.title?.[0]?.plain_text || "",
        section: p.properties?.Section?.select?.name || "global",
        active: p.properties?.Active?.checkbox ?? false,
        notes: p.properties?.Notes?.rich_text?.[0]?.plain_text || "",
        content: p.properties?.Content?.rich_text?.[0]?.plain_text || "",
        lastEdited: p.last_edited_time || "",
      })));
    } catch(e) { setConfigBlocks([]); }
    setConfigLoading(false);
  }, []);

  ue(() => { if (activePanel === "agents") loadConfig(); }, [activePanel]);

  const handleToggleBlock = async (block) => {
    const updated = { ...block, active: !block.active };
    setConfigBlocks(prev => prev.map(b => b.id === block.id ? updated : b));
    await fetch(`${WORKER_URL}/page/${block.id}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ properties: { Active: { checkbox: updated.active } } }),
    });
  };

  const openEdit = (block) => {
    setEditingBlock(block);
    setEditContent(block.content);
    setEditNotes(block.notes);
    setSaveMsg(null);
  };

  const saveEdit = async () => {
    if (!editingBlock) return;
    setSavingBlock(true);
    setSaveMsg(null);
    try {
      await fetch(`${WORKER_URL}/page/${editingBlock.id}`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: {
          Content: { rich_text: [{ text: { content: editContent.slice(0, 2000) } }] },
          Notes:   { rich_text: [{ text: { content: editNotes } }] },
        }}),
      });
      setConfigBlocks(prev => prev.map(b => b.id === editingBlock.id
        ? { ...b, content: editContent, notes: editNotes }
        : b));
      setSaveMsg("Saved ✓");
      setTimeout(() => { setSaveMsg(null); setEditingBlock(null); }, 1200);
      if (onAgentConfigChange) onAgentConfigChange();
    } catch(e) { setSaveMsg("Error: " + e.message); }
    setSavingBlock(false);
  };

  // ── Sub-agent helpers ──────────────────────────────────────────────────────
  const subAgents = um(() => {
    if (!configBlocks) return [];
    return configBlocks.filter(b => b.section === "sub_agent");
  }, [configBlocks]);

  const parseSubMeta = (content) => {
    try { return JSON.parse(content); } catch { return {}; }
  };

  const createSubAgent = async () => {
    const meta = { model: subForm.model, tools: subForm.tools, databases: subForm.databases, parent: "system", createdAt: new Date().toISOString().split("T")[0] };
    setSavingSubAgent(true); setSubSaveMsg(null);
    try {
      const key = "sub_" + subForm.name.toLowerCase().replace(/[^a-z0-9]+/g, "_");
      const r = await fetch(`${WORKER_URL}/page`, {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ parent: { database_id: DB.agentConfig }, properties: {
          Name:    { title: [{ text: { content: key } }] },
          Section: { select: { name: "sub_agent" } },
          Notes:   { rich_text: [{ text: { content: subForm.notes } }] },
          Content: { rich_text: [{ text: { content: JSON.stringify(meta) } }] },
          Active:  { checkbox: true },
        }}),
      });
      const created = await r.json();
      // Write prompt as page body via Worker
      if (subForm.prompt && created.id) {
        await fetch(`${WORKER_URL}/page/${created.id}/append`, {
          method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ blocks: [{ type: "paragraph", paragraph: { rich_text: [{ type: "text", text: { content: subForm.prompt } }] } }] }),
        });
      }
      setSubSaveMsg("Created ✓");
      await loadConfig();
      setTimeout(() => { setSubSaveMsg(null); setSelectedNode(null); setSubForm({ name:"", notes:"", model:"claude-haiku-4-5", databases:[], tools:[], prompt:"" }); }, 1400);
    } catch(e) { setSubSaveMsg("Error: " + e.message); }
    setSavingSubAgent(false);
  };

  const saveSubAgentEdit = async () => {
    if (!editSubForm) return;
    const meta = { model: editSubForm.model, tools: editSubForm.tools, databases: editSubForm.databases, parent: "system" };
    setSavingSubAgent(true); setSubSaveMsg(null);
    try {
      await fetch(`${WORKER_URL}/page/${editSubForm.id}`, {
        method: "PATCH", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ properties: {
          Notes:   { rich_text: [{ text: { content: editSubForm.notes } }] },
          Content: { rich_text: [{ text: { content: JSON.stringify(meta) } }] },
          Active:  { checkbox: editSubForm.active },
        }}),
      });
      setSubSaveMsg("Saved ✓");
      await loadConfig();
      setTimeout(() => setSubSaveMsg(null), 1400);
    } catch(e) { setSubSaveMsg("Error: " + e.message); }
    setSavingSubAgent(false);
  };

  const deleteSubAgent = async (id) => {
    setDeletingSubAgent(true);
    try {
      await fetch(`${WORKER_URL}/page/${id}`, {
        method: "PATCH", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ archived: true }),
      });
      await loadConfig();
      setSelectedNode(null); setEditSubForm(null);
    } catch(e) {}
    setDeletingSubAgent(false);
  };

  const filteredBlocks = um(() => {
    if (!configBlocks) return [];
    return filterSection === "all"
      ? configBlocks
      : configBlocks.filter(b => b.section === filterSection);
  }, [configBlocks, filterSection]);

  const sections = um(() => {
    if (!configBlocks) return [];
    return ["all", ...new Set(configBlocks.map(b => b.section))];
  }, [configBlocks]);

  // ── System Manager system prompt — loaded from Notion Agent Config (section: system) ──
  const systemPrompt = React.useMemo(() => {
    if (agentConfig) {
      const dynamic = buildDynamicPrompt(agentConfig, DB, "system");
      if (dynamic) return dynamic;
    }
    return "You are the System Manager, the super-agent for this production management app. " +
      "Databases: projects=" + DB.projects + ", skus=" + DB.skus + ", vendors=" + DB.vendors +
      ", rules=" + DB.rules + ", notifications=" + DB.notifications + ", agentConfig=" + DB.agentConfig +
      ", queue=" + DB.queue + ". " +
      "Use your tools to inspect the current state of the system. Always confirm before making config changes.";
  }, [agentConfig]);

  // Use a ref to track message history — avoids stale-closure bugs
  const historyRef = ur([]);

  // ── Chat submit ─────────────────────────────────────────────────────────────
  const submit = uc(async (overrideText) => {
    const text = (overrideText !== undefined ? overrideText : input).trim();
    if (!text || loading) return;
    setInput("");
    const userMsg = { role: "user", content: text };
    const currentHistory = [...historyRef.current, userMsg];
    historyRef.current = currentHistory;
    setDisplay(d => [...d, { type: "user", text }]);
    abortRef.current = false;
    setLoading(true);
    setActiveTool(null);
    try {
      const { text: reply } = await runAgent(
        currentHistory,
        (toolName) => setActiveTool(toolName.replace(/_/g, " ")),
        abortRef,
        abortCtrlRef,
        systemPrompt,
        { model: MODEL, maxTokens: 3000, tools: SYSTEM_TOOLS, callWorkerFn: callSystemTool }
      );
      historyRef.current = [...currentHistory, { role: "assistant", content: reply }];
      setDisplay(d => [...d, { type: "assistant", text: reply }]);
    } catch(err) {
      const msg = err.message;
      const friendly = msg === "ABORTED" ? "Stopped." : msg === "429" ? "Rate limit — give it a moment." : "Error: " + msg;
      setDisplay(d => [...d, { type: "assistant", text: friendly }]);
    } finally {
      setLoading(false);
      setActiveTool(null);
    }
  }, [input, loading, systemPrompt]);

  // ── Panels ──────────────────────────────────────────────────────────────────
  const PANELS = [
    { id: "overview",  label: "Overview",     icon: "◈" },
    { id: "agents",    label: "Agent Config", icon: "◆" },
    { id: "databases", label: "Databases",    icon: "⊞" },
    { id: "chat",      label: "System Chat",  icon: "▸" },
  ];

  const SECTION_COLORS = {
    pm: "#4A7FC1", design: "#8A5FC1", inventory: "#3A8A4A",
    coordinator: D.accent, global: D.amber, shared: D.amber,
    system: "#E05A2B", inbox: "#7A9EC1", sub_agent: "#3A7A6A",
  };
  const CORE_AGENTS = [
    { id: "pm",          label: "Project Manager",       model: "Haiku 4.5", section: "pm",          desc: "Projects, statuses, vendor queries, timelines." },
    { id: "design",      label: "Design Manager",        model: "Haiku 4.5", section: "design",      desc: "Design files, file tags, SKU codes, asset types." },
    { id: "inventory",   label: "Inventory Manager",     model: "Haiku 4.5", section: "inventory",   desc: "Stock levels, warehouse quantities, incoming supply." },
    { id: "coordinator", label: "Coordinator",           model: "Sonnet 4",  section: "coordinator", desc: "Automation builder, cross-system ops, full tools." },
    { id: "inbox",       label: "Communications Mgr",   model: "Haiku 4.5", section: "inbox",       desc: "Inbox agent — acts on notifications and emails." },
    { id: "system",      label: "System Manager",        model: "Sonnet 4",  section: "system",      desc: "Config editor, troubleshooting, architecture." },
  ];

  // ── Styles ──────────────────────────────────────────────────────────────────
  const pill = (active) => ({
    padding: isMobile ? "7px 14px" : "7px 16px", border: `1px solid ${active ? D.accent : D.border2}`,
    borderRadius: 999, background: active ? D.accentPale : "transparent",
    color: active ? D.accent : D.textMid, fontFamily: mono,
    fontSize: 11,
    cursor: "pointer", transition: "all 0.13s", outline: "none",
  });

  const card = {
    background: D.surface, border: `1px solid ${D.border}`,
    borderRadius: 12, padding: "18px 20px",
  };

  const labelStyle = {
    fontFamily: mono, fontSize: 11, letterSpacing: "0.14em",
    textTransform: "uppercase", color: D.muted,
  };

  const valStyle = {
    fontFamily: mono, fontSize: 11, color: D.text,
    letterSpacing: "0.02em", marginTop: 4,
  };

  return (
    <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0, background: D.bg, color: D.text }}>

      {/* ── Top bar ── */}
      <div style={{
        flexShrink: 0, background: D.surface,
        borderBottom: `1px solid ${D.border}`,
        display: "flex", flexDirection: "row",
        alignItems: "center",
        padding: "0 28px", gap: 8,
        height: 44,
      }}>
        <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase", color: D.accent }}>◈</span>
        <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.18em", textTransform: "uppercase", color: D.text, fontWeight: 700 }}>System</span>
        <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: D.muted, marginLeft: 4 }}>/ Management Console</span>
      </div>


      {/* ── Overview Panel ── */}
      {activePanel === "overview" && (
        <div style={{ flex: 1, overflowY: "auto", padding: isMobile ? "20px 16px" : "32px 36px" }}>
          <div style={{ maxWidth: 860, margin: "0 auto" }}>
            <div style={{ fontFamily: mono, fontSize: 11, color: D.accent, letterSpacing: "0.18em", textTransform: "uppercase", marginBottom: 6 }}>System Overview</div>
            <div style={{ fontFamily: mono, fontSize: 13, color: D.text, lineHeight: 1.6, marginBottom: 36 }}>
              Production Management Dashboard — Agent Architecture
            </div>

            {/* Agent cards */}
            <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted, marginBottom: 12 }}>Active Agents</div>
            <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "repeat(auto-fill, minmax(240px, 1fr))", gap: 12, marginBottom: 36 }}>
              {[
                { name: "Project Manager",        model: "Haiku 4.5", section: "pm",          desc: "Projects, statuses, vendor queries, visualizations." },
                { name: "Design Manager",          model: "Haiku 4.5", section: "design",      desc: "Design files, file tags, SKU codes, asset types." },
                { name: "Inventory Manager",       model: "Haiku 4.5", section: "inventory",   desc: "Stock levels, warehouse quantities, incoming supply." },
                { name: "Coordinator",             model: "Sonnet 4",  section: "coordinator", desc: "Automation builder, cross-system ops, full tool access." },
                { name: "Assistant Agent",  model: "Haiku 4.5", section: "inbox",       desc: "Inbox agent — acts on notifications and emails." },
                { name: "System Manager",          model: "Sonnet 4",  section: "system",      desc: "Config editor, troubleshooting, architecture guidance." },
              ].map(a => (
                <div key={a.name} style={{ ...card, position: "relative", overflow: "hidden" }}>
                  <div style={{
                    position: "absolute", top: 0, left: 0, right: 0, height: 2,
                    background: SECTION_COLORS[a.section] || D.accent,
                  }} />
                  <div style={{ fontFamily: mono, fontSize: 12, color: D.text, fontWeight: 700, letterSpacing: "0.06em", marginBottom: 5 }}>{a.name}</div>
                  <div style={{ fontFamily: mono, fontSize: 10, color: SECTION_COLORS[a.section] || D.accent, letterSpacing: "0.1em", textTransform: "uppercase", marginBottom: 8 }}>{a.model}</div>
                  <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.6 }}>{a.desc}</div>
                </div>
              ))}
            </div>

            {/* Database map */}
            <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted, marginBottom: 12 }}>Notion Databases</div>
            <div style={{ ...card, marginBottom: 36 }}>
              <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "1fr 1fr", gap: 12 }}>
                {Object.entries(DB).map(([key, id]) => (
                  <div key={key} style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                    <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.14em", textTransform: "uppercase", color: D.accent }}>{key}</div>
                    <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, letterSpacing: "0.04em", wordBreak: "break-all" }}>{id}</div>
                  </div>
                ))}
              </div>
            </div>

            {/* Execution architecture */}
            <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted, marginBottom: 12 }}>Automation Execution</div>
            <div style={{ ...card, marginBottom: 12 }}>
              {[
                { label: "Fast Path", color: D.green, desc: "Instruction uses {{FieldName}} templates → zero API calls. JS substitution + direct Notion query. Instant." },
                { label: "Slow Path", color: D.amber, desc: "Plain-English instruction → Haiku agentic loop with query_database + post_notification tools. 1–3 API calls." },
                { label: "Worker", color: "#4A7FC1", desc: "Cloudflare Worker handles trigger detection and queuing only. All execution runs in the browser tab." },
              ].map(row => (
                <div key={row.label} style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 4 : 12, alignItems: "flex-start", marginBottom: 10 }}>
                  <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: row.color, width: isMobile ? "auto" : 80, flexShrink: 0, paddingTop: 1 }}>{row.label}</div>
                  <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.6 }}>{row.desc}</div>
                </div>
              ))}
            </div>

            <div style={{ ...card }}>
              <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 10 }}>System Prompt Architecture</div>
              {[
                { label: "Static fallback", desc: "system-prompt.js — hardcoded prompts for all agents. Used when Notion config is unreachable." },
                { label: "Dynamic override", desc: "Agent Config Notion DB — fetched on mount, 5-min cache. Page body preferred (no 2000-char limit)." },
                { label: "Interpolation", desc: "{{db.key}} and [[db.key]] tokens in config content are replaced with real database IDs at runtime." },
              ].map(row => (
                <div key={row.label} style={{ display: "flex", flexDirection: isMobile ? "column" : "row", gap: isMobile ? 4 : 12, alignItems: "flex-start", marginBottom: 8 }}>
                  <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.08em", textTransform: "uppercase", color: D.accent, width: isMobile ? "auto" : 120, flexShrink: 0, paddingTop: 1 }}>{row.label}</div>
                  <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.6 }}>{row.desc}</div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* ── Automations Panel — list above, AI builder chat below ── */}
      {activePanel === "automations" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0, overflow: "hidden" }}>
          <div style={{ flex: 1, minHeight: 0, overflow: "hidden" }}>
            <AutomationsPanel mono={mono} col={D} onNotify={() => {}} />
          </div>
          <div style={{ flexShrink: 0, borderTop: `1px solid ${D.border}`, height: 320, display: "flex", flexDirection: "column", overflow: "hidden" }}>
            <CoordinatorChat onNotify={() => {}} agentConfig={agentConfig} coordTab="chat" setCoordTab={() => {}} compactMode={true} />
          </div>
        </div>
      )}

      {/* ── Agent Config Panel ── */}
      {activePanel === "agents" && (
        <div style={{ flex: 1, display: "flex", flexDirection: isMobile ? "column" : "row", minHeight: 0 }}>

          {/* ── LEFT: Agent tree sidebar ── */}
          <div style={{ width: isMobile ? "100%" : 300, maxHeight: isMobile ? 220 : "none", flexShrink: 0, borderRight: isMobile ? "none" : `1px solid ${D.border}`, borderBottom: isMobile ? `1px solid ${D.border}` : "none", display: "flex", flexDirection: "column", background: D.surface }}>
            <div style={{ padding: "12px 16px 10px", borderBottom: `1px solid ${D.border}`, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
              <span style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted }}>Agent Network</span>
              <button onClick={loadConfig} style={{ background: "none", border: "none", color: D.muted, cursor: "pointer", fontFamily: mono, fontSize: 12, padding: "2px 4px", borderRadius: 6 }} title="Refresh">↺</button>
            </div>

            <div style={{ flex: 1, overflowY: "auto" }}>
              {configLoading && <div style={{ padding: 20, textAlign: "center", fontFamily: mono, fontSize: 10, color: D.muted, letterSpacing: "0.1em" }}>Loading…</div>}

              {!configLoading && <>
                {/* CORE AGENTS */}
                <div style={{ padding: "10px 16px 4px", fontFamily: mono, fontSize: 10, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted }}>Core Agents</div>
                {CORE_AGENTS.map(agent => {
                  const isSelected = selectedNode?.type === "core" && selectedNode?.id === agent.id;
                  const color = SECTION_COLORS[agent.section] || D.accent;
                  const blocksForAgent = agentConfig?.[agent.section] || [];
                  return (
                    <div key={agent.id}
                      onClick={() => {
                        setSelectedNode({ type: "core", ...agent });
                        setExpandedBlocks(new Set());
                      }}
                      style={{
                        padding: "10px 16px", cursor: "pointer",
                        background: isSelected ? D.surf2 : "transparent",
                        borderLeft: isSelected ? `3px solid ${color}` : "3px solid transparent",
                        transition: "all 0.12s",
                      }}
                      onMouseEnter={e => { if (!isSelected) e.currentTarget.style.background = D.surf2; }}
                      onMouseLeave={e => { if (!isSelected) e.currentTarget.style.background = "transparent"; }}
                    >
                      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                        <div style={{ width: 7, height: 7, borderRadius: 1, background: color, flexShrink: 0, transform: "rotate(45deg)" }} />
                        <span style={{ fontFamily: mono, fontSize: 11, color: isSelected ? D.text : D.textMid, flex: 1, letterSpacing: "0.03em" }}>{agent.label}</span>
                        <span style={{ fontFamily: mono, fontSize: 9, color: color, background: color + "22", padding: "2px 6px", borderRadius: 999, letterSpacing: "0.06em" }}>{agent.model.includes("Haiku") ? "Haiku" : "Sonnet"}</span>
                      </div>
                      {blocksForAgent.length > 0 && (
                        <div style={{ marginTop: 4, paddingLeft: 15, fontFamily: mono, fontSize: 10, color: D.muted }}>
                          {blocksForAgent.length} config block{blocksForAgent.length !== 1 ? "s" : ""}
                        </div>
                      )}
                    </div>
                  );
                })}

                {/* SUB-AGENTS */}
                <div style={{ padding: "14px 16px 4px", fontFamily: mono, fontSize: 10, letterSpacing: "0.16em", textTransform: "uppercase", color: D.muted, display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                  <span>Sub-Agents</span>
                  <span style={{ color: D.surf3, fontSize: 9 }}>via System Manager</span>
                </div>

                {subAgents.length === 0 && !configLoading && (
                  <div style={{ padding: "8px 16px 4px", fontFamily: mono, fontSize: 11, color: D.muted, fontStyle: "italic", lineHeight: 1.5 }}>
                    No sub-agents yet. Create one to delegate specialized tasks.
                  </div>
                )}

                {subAgents.map(sub => {
                  const meta = parseSubMeta(sub.content);
                  const isSelected = selectedNode?.type === "sub" && selectedNode?.id === sub.id;
                  return (
                    <div key={sub.id}
                      onClick={() => {
                        setSelectedNode({ type: "sub", ...sub, meta });
                        setEditSubForm({ ...sub, ...meta, notes: sub.notes, active: sub.active });
                      }}
                      style={{
                        padding: "9px 16px 9px 28px", cursor: "pointer",
                        background: isSelected ? D.surf3 : "transparent",
                        borderLeft: isSelected ? `3px solid ${D.green}` : "3px solid transparent",
                        transition: "all 0.12s", position: "relative",
                      }}
                      onMouseEnter={e => { if (!isSelected) e.currentTarget.style.background = D.surf3; }}
                      onMouseLeave={e => { if (!isSelected) e.currentTarget.style.background = "transparent"; }}
                    >
                      {/* connector line */}
                      <div style={{ position: "absolute", left: 20, top: 0, bottom: "50%", width: 1, borderLeft: `1px dashed ${D.border2}` }} />
                      <div style={{ position: "absolute", left: 20, top: "50%", width: 8, height: 1, borderTop: `1px dashed ${D.border2}` }} />
                      <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                        <div style={{ width: 6, height: 6, borderRadius: "50%", background: sub.active ? D.green : D.muted, flexShrink: 0 }} />
                        <span style={{ fontFamily: mono, fontSize: 11, color: isSelected ? D.text : D.textMid, flex: 1, letterSpacing: "0.03em" }}>
                          {sub.notes || sub.key}
                        </span>
                        <span style={{ fontFamily: mono, fontSize: 9, color: D.green, background: D.green + "22", padding: "2px 6px", borderRadius: 999 }}>
                          {meta.model?.includes("haiku") ? "Haiku" : meta.model?.includes("sonnet") ? "Sonnet" : "?"}
                        </span>
                      </div>
                      {sub.key && <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, marginTop: 2, paddingLeft: 12 }}>{sub.key}</div>}
                    </div>
                  );
                })}

                {/* New sub-agent button */}
                <div style={{ padding: "10px 16px" }}>
                  <button
                    onClick={() => { setSelectedNode({ type: "new" }); setSubForm({ name:"", notes:"", model:"claude-haiku-4-5", databases:[], tools:[], prompt:"" }); }}
                    style={{
                      width: "100%", padding: "10px 0", background: "transparent",
                      border: `1px dashed ${D.border2}`, borderRadius: 8,
                      fontFamily: mono, fontSize: 11,
                      color: D.muted, cursor: "pointer", transition: "all 0.14s",
                    }}
                    onMouseEnter={e => { e.currentTarget.style.borderColor = D.green; e.currentTarget.style.color = D.green; }}
                    onMouseLeave={e => { e.currentTarget.style.borderColor = D.border2; e.currentTarget.style.color = D.muted; }}
                  >
                    + New Sub-Agent
                  </button>
                </div>
              </>}
            </div>
          </div>

          {/* ── RIGHT: Dynamic content panel ── */}
          <div style={{ flex: 1, overflowY: "auto", minWidth: 0 }}>

            {/* DEFAULT — hierarchy visualization */}
            {!selectedNode && (
              <div style={{ padding: isMobile ? "20px 16px" : "36px 40px" }}>
                <div style={{ fontFamily: mono, fontSize: 11, color: D.accent, letterSpacing: "0.16em", textTransform: "uppercase", marginBottom: 6 }}>Agent Architecture</div>
                <div style={{ fontFamily: mono, fontSize: 11, color: D.muted, marginBottom: 36, lineHeight: 1.6 }}>
                  Click any agent to view its configuration. Sub-agents are delegated tasks by the System Manager.
                </div>

                {/* SVG hierarchy tree */}
                <div style={{ display: "flex", justifyContent: "center", marginBottom: 36 }}>
                  <svg width="700" height="260" viewBox="0 0 700 260" style={{ overflow: "visible" }}>
                    {/* System Manager — top center */}
                    <g onClick={() => setSelectedNode({ type: "core", ...CORE_AGENTS.find(a => a.id === "system") })} style={{ cursor: "pointer" }}>
                      <rect x="275" y="10" width="150" height="44" rx="8" fill={D.surf2} stroke="#E05A2B" strokeWidth="1.5" />
                      <text x="350" y="28" textAnchor="middle" fill="#E05A2B" fontSize="7" fontFamily="Outfit, sans-serif" letterSpacing="1">◈ SYSTEM MANAGER</text>
                      <text x="350" y="44" textAnchor="middle" fill={D.muted} fontSize="6" fontFamily="Outfit, sans-serif">Sonnet 4</text>
                    </g>

                    {/* Connection lines to core agents */}
                    {[
                      { x: 58,  label: "PM",        color: "#4A7FC1", section: "pm" },
                      { x: 175, label: "DESIGN",     color: "#8A5FC1", section: "design" },
                      { x: 292, label: "INVENTORY",  color: "#3A8A4A", section: "inventory" },
                      { x: 409, label: "COORD.",     color: C.orange, section: "coordinator" },
                      { x: 526, label: "COMMS",      color: "#7A9EC1", section: "inbox" },
                    ].map((a, i) => (
                      <g key={a.section}>
                        <line x1="350" y1="54" x2={a.x + 55} y2="160" stroke={D.border} strokeWidth="1" strokeDasharray="4,3" opacity="0.5" />
                        <g onClick={() => setSelectedNode({ type: "core", ...CORE_AGENTS.find(c => c.section === a.section) })} style={{ cursor: "pointer" }}>
                          <rect x={a.x} y="160" width="110" height="40" rx="7" fill={D.surf2} stroke={a.color} strokeWidth="1.2" />
                          <text x={a.x + 55} y="176" textAnchor="middle" fill={a.color} fontSize="6.5" fontFamily="Outfit, sans-serif" letterSpacing="0.5">{a.label}</text>
                          <text x={a.x + 55} y="191" textAnchor="middle" fill={D.muted} fontSize="5.5" fontFamily="Outfit, sans-serif">Haiku 4.5</text>
                        </g>
                      </g>
                    ))}

                    {/* Sub-agents row (if any) */}
                    {subAgents.slice(0, 4).map((sub, i) => {
                      const tx = 80 + i * 170;
                      const meta = parseSubMeta(sub.content);
                      return (
                        <g key={sub.id} onClick={() => { setSelectedNode({ type: "sub", ...sub, meta }); setEditSubForm({ ...sub, ...meta, notes: sub.notes, active: sub.active }); }} style={{ cursor: "pointer" }}>
                          <line x1="350" y1="54" x2={tx + 55} y2="225" stroke={D.green} strokeWidth="0.8" strokeDasharray="3,4" opacity="0.35" />
                          <rect x={tx} y="225" width="110" height="34" rx="6" fill={D.surf3} stroke={sub.active ? D.green : D.border2} strokeWidth="1" strokeDasharray="4,2" />
                          <text x={tx + 55} y="240" textAnchor="middle" fill={D.textMid} fontSize="6" fontFamily="Outfit, sans-serif" letterSpacing="0.3">{(sub.notes || sub.key).slice(0, 14)}</text>
                          <text x={tx + 55} y="252" textAnchor="middle" fill={D.muted} fontSize="5.5" fontFamily="Outfit, sans-serif">sub-agent</text>
                        </g>
                      );
                    })}

                    {subAgents.length === 0 && (
                      <g onClick={() => { setSelectedNode({ type: "new" }); setSubForm({ name:"", notes:"", model:"claude-haiku-4-5", databases:[], tools:[], prompt:"" }); }} style={{ cursor: "pointer" }}>
                        <line x1="350" y1="54" x2="350" y2="225" stroke={D.border} strokeWidth="0.8" strokeDasharray="3,4" opacity="0.3" />
                        <rect x="295" y="225" width="110" height="34" rx="6" fill="transparent" stroke={D.border} strokeWidth="1" strokeDasharray="4,2" />
                        <text x="350" y="243" textAnchor="middle" fill={D.muted} fontSize="6.5" fontFamily="Outfit, sans-serif">+ sub-agent</text>
                      </g>
                    )}
                  </svg>
                </div>

                {/* Concept explanation */}
                <div style={{ display: "grid", gridTemplateColumns: isMobile ? "1fr" : "1fr 1fr", gap: 12, maxWidth: 620 }}>
                  {[
                    { icon: "◆", color: D.accent, title: "Core Agents", body: "Built-in agents for PM, Design, Inventory, Coordinator, and Comms. Their prompts are stored in Notion and editable here." },
                    { icon: "○", color: D.green,  title: "Sub-Agents",  body: "User-defined agents that run under the System Manager. Scoped to specific databases and tool sets. Good for repeatable, specialized tasks." },
                  ].map(c => (
                    <div key={c.title} style={{ background: D.surface, border: `1px solid ${D.border}`, borderRadius: 10, padding: "14px 16px" }}>
                      <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 6 }}>
                        <span style={{ color: c.color, fontFamily: mono, fontSize: 13 }}>{c.icon}</span>
                        <span style={{ fontFamily: mono, fontSize: 12, color: D.text, fontWeight: 700, letterSpacing: "0.04em" }}>{c.title}</span>
                      </div>
                      <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.7 }}>{c.body}</div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {/* CORE AGENT — config viewer in plain English */}
            {selectedNode?.type === "core" && (() => {
              const agent = selectedNode;
              const color = SECTION_COLORS[agent.section] || D.accent;
              const blocks = agentConfig?.[agent.section] || [];
              const globalBlocks = agentConfig?.["global"] || agentConfig?.["shared"] || [];
              const allBlocks = [...blocks, ...globalBlocks];
              return (
                <div style={{ padding: isMobile ? "20px 16px" : "28px 36px" }}>
                  {/* Agent header */}
                  <div style={{ display: "flex", alignItems: "flex-start", gap: 16, marginBottom: 28, paddingBottom: 20, borderBottom: `1px solid ${D.border}` }}>
                    <div style={{ width: 40, height: 40, borderRadius: 10, background: color + "22", border: `1.5px solid ${color}`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                      <div style={{ width: 10, height: 10, background: color, borderRadius: 2, transform: "rotate(45deg)" }} />
                    </div>
                    <div style={{ flex: 1 }}>
                      <div style={{ fontFamily: mono, fontSize: 14, color: D.text, fontWeight: 700, letterSpacing: "0.04em", marginBottom: 3 }}>{agent.label}</div>
                      <div style={{ fontFamily: mono, fontSize: 10, color: color, letterSpacing: "0.12em", textTransform: "uppercase", marginBottom: 6 }}>{agent.model} — Section: {agent.section}</div>
                      <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.6 }}>{agent.desc}</div>
                    </div>
                    <button onClick={() => setSelectedNode(null)} style={{ background: "none", border: `1px solid ${D.border}`, color: D.muted, borderRadius: 6, padding: "7px 12px", fontFamily: mono, fontSize: 11, cursor: "pointer", flexShrink: 0 }}>✕</button>
                  </div>

                  {/* Config blocks */}
                  {allBlocks.length === 0 && (
                    <div style={{ fontFamily: mono, fontSize: 11, color: D.muted, padding: "20px 0", lineHeight: 1.7 }}>
                      No Notion config blocks found for this agent. It's running on the static fallback prompt in system-prompt.js.
                      <br /><br />
                      To create a dynamic config, add a page to the Agent Config database with Section = "{agent.section}".
                    </div>
                  )}

                  {allBlocks.length > 0 && (
                    <div>
                      <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 14 }}>
                        Configuration Blocks ({allBlocks.length})
                      </div>
                      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                        {allBlocks.map((block, i) => {
                          const isExpanded = expandedBlocks.has(block.key);
                          const isGlobal = block.section === "global" || block.section === "shared";
                          const blockColor = isGlobal ? D.amber : color;
                          return (
                            <div key={block.key} style={{ background: D.surface, border: `1px solid ${D.border}`, borderRadius: 10, overflow: "hidden" }}>
                              {/* Block header */}
                              <div style={{ padding: "14px 16px", display: "flex", gap: 12, alignItems: "flex-start" }}>
                                <div style={{ flexShrink: 0, marginTop: 2 }}>
                                  <div style={{ width: 6, height: 6, borderRadius: 1, background: blockColor, transform: "rotate(45deg)" }} />
                                </div>
                                <div style={{ flex: 1, minWidth: 0 }}>
                                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                                    <span style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", color: blockColor, textTransform: "uppercase" }}>{block.key}</span>
                                    {isGlobal && <span style={{ fontFamily: mono, fontSize: 9, background: D.amber + "22", color: D.amber, padding: "2px 7px", borderRadius: 999, letterSpacing: "0.06em" }}>global</span>}
                                  </div>
                                  {/* Plain English description */}
                                  <div style={{ fontFamily: mono, fontSize: 11, color: D.text, lineHeight: 1.7 }}>
                                    {block.notes || "No description. Add a Notes value to this block in Notion to document its purpose."}
                                  </div>
                                  {/* Snippet of what it actually says */}
                                  {!isExpanded && block.content && (
                                    <div style={{ marginTop: 8, fontFamily: mono, fontSize: 10, color: D.muted, lineHeight: 1.6, background: D.surf2, borderRadius: 6, padding: "8px 10px", borderLeft: `2px solid ${blockColor}40` }}>
                                      {block.content.slice(0, 180).replace(/#+\s/g, "").replace(/\*\*/g, "")}{block.content.length > 180 ? "…" : ""}
                                    </div>
                                  )}
                                </div>
                                <button
                                  onClick={() => setExpandedBlocks(prev => {
                                    const next = new Set(prev);
                                    next.has(block.key) ? next.delete(block.key) : next.add(block.key);
                                    return next;
                                  })}
                                  style={{ flexShrink: 0, background: "none", border: `1px solid ${D.border}`, borderRadius: 6, padding: "6px 12px", fontFamily: mono, fontSize: 10, color: D.muted, cursor: "pointer", whiteSpace: "nowrap" }}
                                >
                                  {isExpanded ? "▲ collapse" : "▼ full prompt"}
                                </button>
                              </div>
                              {/* Expanded: full prompt content */}
                              {isExpanded && (
                                <div style={{ borderTop: `1px solid ${D.border}`, padding: "14px 16px" }}>
                                  <div style={{ fontFamily: mono, fontSize: 10, letterSpacing: "0.1em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Prompt Content</div>
                                  <pre style={{ fontFamily: MONO, fontSize: 11, color: D.textMid, lineHeight: 1.75, whiteSpace: "pre-wrap", wordBreak: "break-word", background: D.surf2, borderRadius: 8, padding: "14px 16px", margin: 0, border: `1px solid ${D.border}` }}>
                                    {block.content || "(empty)"}
                                  </pre>
                                  <div style={{ marginTop: 10, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
                                    <button
                                      onClick={() => {
                                        setEditingBlock({ id: null, key: block.key, section: block.section, content: block.content, notes: block.notes, active: true });
                                        setEditContent(block.content);
                                        setEditNotes(block.notes);
                                        setSaveMsg(null);
                                        setActivePanel("agents_edit");
                                      }}
                                      style={{ background: blockColor, color: "#fff", border: "none", borderRadius: 7, padding: "8px 18px", fontFamily: mono, fontSize: 11, cursor: "pointer" }}
                                    >
                                      Edit This Block
                                    </button>
                                    <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, display: "flex", alignItems: "center" }}>
                                      Changes take effect within 5 min
                                    </div>
                                  </div>
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  )}
                </div>
              );
            })()}

            {/* NEW SUB-AGENT — creation form */}
            {selectedNode?.type === "new" && (
              <div style={{ padding: isMobile ? "20px 16px" : "28px 36px", maxWidth: 680 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 12, marginBottom: 24, paddingBottom: 18, borderBottom: `1px solid ${D.border}` }}>
                  <div style={{ width: 36, height: 36, borderRadius: 9, border: `1.5px dashed ${D.green}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                    <span style={{ color: D.green, fontFamily: mono, fontSize: 14 }}>+</span>
                  </div>
                  <div>
                    <div style={{ fontFamily: mono, fontSize: 13, color: D.text, fontWeight: 700, letterSpacing: "0.04em" }}>New Sub-Agent</div>
                    <div style={{ fontFamily: mono, fontSize: 11, color: D.muted, marginTop: 2 }}>Runs under System Manager · Delegates specialized tasks</div>
                  </div>
                  <button onClick={() => setSelectedNode(null)} style={{ marginLeft: "auto", background: "none", border: `1px solid ${D.border}`, color: D.muted, borderRadius: 6, padding: "7px 12px", fontFamily: mono, fontSize: 11, cursor: "pointer" }}>✕</button>
                </div>

                {/* Form fields */}
                {[
                  { label: "Agent Name", hint: "Short human name, e.g. SKU Analyst", key: "name", type: "input" },
                  { label: "Purpose / Description", hint: "What does this agent do? This becomes its Notes field.", key: "notes", type: "input" },
                ].map(f => (
                  <div key={f.key} style={{ marginBottom: 16 }}>
                    <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 6 }}>{f.label}</div>
                    <input
                      value={subForm[f.key]} onChange={e => setSubForm(p => ({ ...p, [f.key]: e.target.value }))}
                      placeholder={f.hint}
                      style={{ width: "100%", fontFamily: mono, fontSize: 12, color: D.text, background: D.surf2, border: `1px solid ${D.border}`, borderRadius: 8, padding: "10px 13px", outline: "none", boxSizing: "border-box" }}
                      onFocus={e => e.target.style.borderColor = D.green}
                      onBlur={e => e.target.style.borderColor = D.border}
                    />
                  </div>
                ))}

                {/* Model picker */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Model</div>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    {[["claude-haiku-4-5", "Haiku 4.5", "Fast · cheap · great for focused tasks"],["claude-sonnet-4-20250514","Sonnet 4","Stronger reasoning · complex analysis"]].map(([val, label, desc]) => (
                      <div key={val} onClick={() => setSubForm(p => ({ ...p, model: val }))}
                        style={{ flex: 1, minWidth: 140, padding: "10px 12px", border: `1.5px solid ${subForm.model === val ? D.green : D.border}`, borderRadius: 9, background: subForm.model === val ? D.green + "18" : D.surf2, cursor: "pointer", transition: "all 0.12s" }}>
                        <div style={{ fontFamily: mono, fontSize: 12, color: subForm.model === val ? D.green : D.text, fontWeight: 700, marginBottom: 3 }}>{label}</div>
                        <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, lineHeight: 1.4 }}>{desc}</div>
                      </div>
                    ))}
                  </div>
                </div>

                {/* Database access */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Database Access</div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: 7 }}>
                    {Object.entries(DB).map(([key]) => {
                      const checked = subForm.databases.includes(key);
                      return (
                        <div key={key} onClick={() => setSubForm(p => ({ ...p, databases: checked ? p.databases.filter(d => d !== key) : [...p.databases, key] }))}
                          style={{ padding: "6px 14px", border: `1px solid ${checked ? D.green : D.border}`, borderRadius: 999, background: checked ? D.green + "18" : "transparent", cursor: "pointer", fontFamily: mono, fontSize: 11, color: checked ? D.green : D.muted, transition: "all 0.1s" }}>
                          {checked ? "✓ " : ""}{key}
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Tool access */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Tool Permissions</div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: 7 }}>
                    {["query_database","get_page","create_page","update_page","post_notification","run_subagent"].map(tool => {
                      const checked = subForm.tools.includes(tool);
                      return (
                        <div key={tool} onClick={() => setSubForm(p => ({ ...p, tools: checked ? p.tools.filter(t => t !== tool) : [...p.tools, tool] }))}
                          style={{ padding: "6px 14px", border: `1px solid ${checked ? D.amber : D.border}`, borderRadius: 999, background: checked ? D.amber + "18" : "transparent", cursor: "pointer", fontFamily: mono, fontSize: 11, color: checked ? D.amber : D.muted, transition: "all 0.1s" }}>
                          {checked ? "✓ " : ""}{tool.replace(/_/g, " ")}
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Prompt */}
                <div style={{ marginBottom: 20 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 6 }}>System Prompt</div>
                  <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, marginBottom: 6, lineHeight: 1.5 }}>
                    Use {"{{db.skus}}"}, {"{{db.projects}}"} etc. for database ID substitution.
                  </div>
                  <textarea
                    value={subForm.prompt} onChange={e => setSubForm(p => ({ ...p, prompt: e.target.value }))}
                    rows={8}
                    placeholder={"You are a specialized agent that...\n\nYour job is to...\n\nAlways confirm before writing."}
                    style={{ width: "100%", fontFamily: mono, fontSize: 12, color: D.text, background: D.surf2, border: `1px solid ${D.border}`, borderRadius: 8, padding: "11px 13px", outline: "none", resize: "vertical", lineHeight: 1.7, boxSizing: "border-box" }}
                    onFocus={e => e.target.style.borderColor = D.green}
                    onBlur={e => e.target.style.borderColor = D.border}
                  />
                </div>

                {/* Save row */}
                <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
                  <button onClick={createSubAgent} disabled={savingSubAgent || !subForm.name.trim()}
                    style={{ background: subForm.name.trim() ? D.green : D.border, color: "#fff", border: "none", borderRadius: 8, padding: "10px 24px", fontFamily: mono, fontSize: 11, cursor: subForm.name.trim() ? "pointer" : "default", opacity: savingSubAgent ? 0.6 : 1 }}>
                    {savingSubAgent ? "Creating…" : "Create Sub-Agent"}
                  </button>
                  <button onClick={() => setSelectedNode(null)} style={{ background: "none", border: `1px solid ${D.border}`, color: D.muted, borderRadius: 8, padding: "10px 16px", fontFamily: mono, fontSize: 11, cursor: "pointer" }}>Cancel</button>
                  {subSaveMsg && <span style={{ fontFamily: mono, fontSize: 11, color: subSaveMsg.startsWith("Error") ? D.red : D.green }}>{subSaveMsg}</span>}
                </div>
              </div>
            )}

            {/* EXISTING SUB-AGENT — editor */}
            {selectedNode?.type === "sub" && editSubForm && (
              <div style={{ padding: isMobile ? "20px 16px" : "28px 36px", maxWidth: 680 }}>
                <div style={{ display: "flex", alignItems: "flex-start", gap: 14, marginBottom: 24, paddingBottom: 18, borderBottom: `1px solid ${D.border}` }}>
                  <div style={{ width: 36, height: 36, borderRadius: 9, border: `1.5px solid ${editSubForm.active ? D.green : D.muted}`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <div style={{ width: 8, height: 8, borderRadius: "50%", background: editSubForm.active ? D.green : D.muted }} />
                  </div>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontFamily: mono, fontSize: 13, color: D.text, fontWeight: 700, letterSpacing: "0.04em", marginBottom: 2 }}>{editSubForm.notes || editSubForm.key}</div>
                    <div style={{ fontFamily: mono, fontSize: 10, color: D.muted, letterSpacing: "0.1em" }}>{editSubForm.key} — sub-agent</div>
                  </div>
                  <div style={{ display: "flex", gap: 8, alignItems: "center", flexShrink: 0 }}>
                    {/* Active toggle */}
                    <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <span style={{ fontFamily: mono, fontSize: 10, color: D.muted }}>Active</span>
                      <div onClick={() => setEditSubForm(p => ({ ...p, active: !p.active }))}
                        style={{ width: 36, height: 18, borderRadius: 999, background: editSubForm.active ? D.green : D.border2, position: "relative", cursor: "pointer", transition: "background 0.15s" }}>
                        <div style={{ position: "absolute", top: 3, left: editSubForm.active ? 18 : 3, width: 12, height: 12, borderRadius: "50%", background: "#fff", transition: "left 0.15s" }} />
                      </div>
                    </div>
                    <button onClick={() => setSelectedNode(null)} style={{ background: "none", border: `1px solid ${D.border}`, color: D.muted, borderRadius: 6, padding: "7px 12px", fontFamily: mono, fontSize: 11, cursor: "pointer" }}>✕</button>
                  </div>
                </div>

                {/* Description */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 6 }}>Description</div>
                  <input value={editSubForm.notes} onChange={e => setEditSubForm(p => ({ ...p, notes: e.target.value }))}
                    style={{ width: "100%", fontFamily: mono, fontSize: 12, color: D.text, background: D.surf2, border: `1px solid ${D.border}`, borderRadius: 8, padding: "10px 13px", outline: "none", boxSizing: "border-box" }}
                    onFocus={e => e.target.style.borderColor = D.green} onBlur={e => e.target.style.borderColor = D.border} />
                </div>

                {/* Model */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Model</div>
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    {[["claude-haiku-4-5","Haiku 4.5"],["claude-sonnet-4-20250514","Sonnet 4"]].map(([val, label]) => (
                      <div key={val} onClick={() => setEditSubForm(p => ({ ...p, model: val }))}
                        style={{ padding: "9px 18px", border: `1.5px solid ${(editSubForm.model || "claude-haiku-4-5") === val ? D.green : D.border}`, borderRadius: 8, background: (editSubForm.model || "claude-haiku-4-5") === val ? D.green + "18" : D.surf2, cursor: "pointer", fontFamily: mono, fontSize: 11, color: (editSubForm.model || "claude-haiku-4-5") === val ? D.green : D.textMid }}>
                        {label}
                      </div>
                    ))}
                  </div>
                </div>

                {/* Databases */}
                <div style={{ marginBottom: 16 }}>
                  <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.14em", textTransform: "uppercase", color: D.muted, marginBottom: 8 }}>Database Access</div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: 7 }}>
                    {Object.keys(DB).map(key => {
                      const dbs = editSubForm.databases || [];
                      const checked = dbs.includes(key);
                      return (
                        <div key={key} onClick={() => setEditSubForm(p => ({ ...p, databases: checked ? (p.databases||[]).filter(d=>d!==key) : [...(p.databases||[]), key] }))}
                          style={{ padding: "6px 14px", border: `1px solid ${checked ? D.green : D.border}`, borderRadius: 999, background: checked ? D.green + "18" : "transparent", cursor: "pointer", fontFamily: mono, fontSize: 11, color: checked ? D.green : D.muted }}>
                          {checked ? "✓ " : ""}{key}
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Save / delete row */}
                <div style={{ display: "flex", gap: 10, alignItems: "center", marginTop: 20, flexWrap: "wrap" }}>
                  <button onClick={saveSubAgentEdit} disabled={savingSubAgent}
                    style={{ background: D.green, color: "#fff", border: "none", borderRadius: 8, padding: "10px 22px", fontFamily: mono, fontSize: 11, cursor: "pointer", opacity: savingSubAgent ? 0.6 : 1 }}>
                    {savingSubAgent ? "Saving…" : "Save Changes"}
                  </button>
                  <button onClick={() => { if (window.confirm("Delete this sub-agent?")) deleteSubAgent(editSubForm.id); }}
                    disabled={deletingSubAgent}
                    style={{ background: "none", border: `1px solid ${D.red}`, color: D.red, borderRadius: 8, padding: "10px 16px", fontFamily: mono, fontSize: 11, cursor: "pointer", opacity: deletingSubAgent ? 0.5 : 1 }}>
                    {deletingSubAgent ? "Deleting…" : "Delete"}
                  </button>
                  {subSaveMsg && <span style={{ fontFamily: mono, fontSize: 11, color: subSaveMsg.startsWith("Error") ? D.red : D.green }}>{subSaveMsg}</span>}
                </div>
              </div>
            )}

          </div>
        </div>
      )}


      {/* ── Databases Panel ── */}
      {activePanel === "databases" && (
        <div style={{ flex: 1, overflowY: "auto", padding: isMobile ? "20px 16px" : "32px 36px" }}>
          <div style={{ maxWidth: 820, margin: "0 auto" }}>
            <div style={{ fontFamily: mono, fontSize: 11, color: D.accent, letterSpacing: "0.18em", textTransform: "uppercase", marginBottom: 24 }}>Database Registry</div>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {[
                { key: "projects",      label: "Production — Shipping Timeline", desc: "All production projects. Status, vendor, dates, PO files, notes.", agents: ["PM", "Inventory", "Coordinator"] },
                { key: "skus",          label: "SKUs / Design / Inventory",      desc: "Dual-purpose: design file metadata + warehouse stock levels per location.", agents: ["Design", "Inventory", "PM (analysis)"] },
                { key: "vendors",       label: "Vendors",                         desc: "Vendor contact records, linked to projects via relation property.", agents: ["PM", "Coordinator"] },
                { key: "rules",         label: "Automation Rules",                desc: "Trigger/action pairs. Enabled flag, fire count, last fired timestamp.", agents: ["Coordinator", "System"] },
                { key: "notifications", label: "Inbox / Notifications",           desc: "User-facing alerts and reports. Status: unread → read → archived → deleted.", agents: ["All agents (write)", "Inbox (read)"] },
                { key: "changelog",     label: "Automation Changelog",            desc: "Internal audit log. One-line entries written after each automation run.", agents: ["Automation engine"] },
                { key: "agentConfig",   label: "Agent Config",                    desc: "Dynamic system prompts. Section + key-indexed. Page body preferred.", agents: ["All agents (read)", "System (write)"] },
                { key: "queue",         label: "Execution Queue",                 desc: "Automation run queue. Status: pending → processing → done/failed.", agents: ["Worker (write)", "Browser (process)"] },
              ].map(db => (
                <div key={db.key} style={{ ...card, display: "flex", gap: 16 }}>
                  <div style={{ width: 4, flexShrink: 0, borderRadius: 2, background: D.accent, opacity: 0.6, alignSelf: "stretch" }} />
                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 4, flexWrap: "wrap" }}>
                      <span style={{ fontFamily: mono, fontSize: 12, color: D.text, fontWeight: 700 }}>{db.label}</span>
                      <span style={{ fontFamily: mono, fontSize: 10, color: D.accent, letterSpacing: "0.1em" }}>{db.key}</span>
                    </div>
                    <div style={{ fontFamily: mono, fontSize: 10, color: D.border2, letterSpacing: "0.04em", marginBottom: 8, wordBreak: "break-all" }}>{DB[db.key]}</div>
                    <div style={{ fontFamily: mono, fontSize: 11, color: D.textMid, lineHeight: 1.5, marginBottom: 8 }}>{db.desc}</div>
                    <div style={{ display: "flex", gap: 5, flexWrap: "wrap" }}>
                      {db.agents.map(a => (
                        <span key={a} style={{ fontFamily: mono, fontSize: 10, color: D.muted, background: D.surf3, padding: "3px 8px", borderRadius: 999, letterSpacing: "0.04em" }}>{a}</span>
                      ))}
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* ── Chat Panel ── */}
      {activePanel === "chat" && (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", minHeight: 0 }}>
          <div style={{ flex: 1, overflowY: "auto", padding: isMobile ? "16px 12px" : "20px 28px", display: "flex", flexDirection: "column", gap: 10 }}>

            {display.length === 0 && (
              <div style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 28, padding: "40px 0" }}>
                {/* coordMorph/coordPulse — morphing shapes evoke technical transformation */}
                <div style={{ display: "flex", alignItems: "center", gap: 18 }}>
                  {[
                    { m: "0s", p: "0s" },
                    { m: "-1.333s", p: "-1.333s" },
                    { m: "-2.667s", p: "-2.667s" },
                  ].map(({ m, p }, i) => (
                    <span key={i} style={{ display: "inline-block", animation: `coordPulse 4s ${p} ease-in-out infinite` }}>
                      <svg width="14" height="14" viewBox="0 0 16 16" style={{ display: "block" }}>
                        <path fill={D.accent}
                          d="M 8,2 C 11.314,2 14,4.686 14,8 C 14,11.314 11.314,14 8,14 C 4.686,14 2,11.314 2,8 C 2,4.686 4.686,2 8,2 Z"
                          style={{ animation: `coordMorph 4s ${m} ease-in-out infinite` }} />
                      </svg>
                    </span>
                  ))}
                </div>
                <div style={{ fontFamily: mono, fontSize: 11, letterSpacing: "0.2em", textTransform: "uppercase", color: D.muted }}>System Manager</div>
                <div style={{ fontFamily: mono, fontSize: 13, color: D.textMid, lineHeight: 1.7, maxWidth: 360, textAlign: "center" }}>
                  The super-agent. Ask about app architecture, troubleshoot issues, optimize agent configs, or discuss improvements.
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 8, width: "100%", maxWidth: 480 }}>
                  {[
                    "Why isn't my automation posting to the inbox?",
                    "Review all my agent configs and suggest improvements",
                    "How does the automation execution pipeline work?",
                    "Help me write a new coordinator config block",
                  ].map((p, i) => (
                    <button key={i} onClick={() => submit(p)} style={{
                      background: D.surf2, border: `1px solid ${D.border}`,
                      borderRadius: 10, padding: "11px 16px", textAlign: "left",
                      fontFamily: mono, fontSize: 11, color: D.textMid,
                      cursor: "pointer", transition: "all 0.12s",
                    }}
                      onMouseEnter={e => { e.currentTarget.style.borderColor = D.accent; e.currentTarget.style.color = D.text; }}
                      onMouseLeave={e => { e.currentTarget.style.borderColor = D.border; e.currentTarget.style.color = D.textMid; }}>
                      {p}
                    </button>
                  ))}
                </div>
              </div>
            )}

            {display.map((msg, i) => (
              <div key={i} style={{ display: "flex", justifyContent: msg.type === "user" ? "flex-end" : "flex-start", alignItems: "flex-start", gap: 10 }}>
                {msg.type === "assistant" && (
                  <div style={{ width: 28, height: 28, borderRadius: "50%", background: D.surf3, border: `1px solid ${D.border}`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                    <span style={{ fontFamily: mono, fontSize: 10, color: D.accent }}>◈</span>
                  </div>
                )}
                <div style={{
                  maxWidth: isMobile ? "90%" : "78%",
                  background: msg.type === "user" ? D.accent : D.surf2,
                  color: msg.type === "user" ? "#fff" : D.text,
                  padding: "11px 16px",
                  borderRadius: msg.type === "user" ? "18px 18px 5px 18px" : "18px 18px 18px 5px",
                  fontFamily: mono, fontSize: 12, lineHeight: 1.7,
                  border: msg.type === "user" ? "none" : `1px solid ${D.border}`,
                }}>
                  {msg.type === "assistant"
                    ? <FormattedMessage text={msg.text} mono={mono} C={{ text: D.text, textMid: D.textMid, muted: D.muted, surface: D.surf3, accent: D.accent, border: D.border }} baseSize={12} />
                    : msg.text}
                </div>
              </div>
            ))}

            {loading && (
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                <div style={{ width: 28, height: 28, borderRadius: "50%", background: D.surf3, border: `1px solid ${D.border}`, display: "flex", alignItems: "center", justifyContent: "center" }}>
                  <span style={{ fontFamily: mono, fontSize: 10, color: D.accent }}>◈</span>
                </div>
                <div style={{ fontFamily: mono, fontSize: 11, color: D.accent, letterSpacing: "0.14em", textTransform: "uppercase", display: "flex", alignItems: "center", gap: 8 }}>
                  <span style={{ animation: "spin 1.2s linear infinite", display: "inline-block" }}>◯</span>
                  {activeTool ? activeTool : "thinking"}
                </div>
              </div>
            )}
            <div ref={bottomRef} />
          </div>

          {/* Input bar */}
          <div style={{ padding: isMobile ? "10px 12px 16px" : "12px 24px 18px", flexShrink: 0, borderTop: `1px solid ${D.border}`, background: D.surface }}>
            <div style={{
              display: "flex", alignItems: "center", gap: 10,
              background: D.surf2, borderRadius: 999,
              padding: "8px 8px 8px 20px",
              border: `1px solid ${D.border}`, transition: "border-color 0.15s",
            }}
              onFocusCapture={e => e.currentTarget.style.borderColor = D.accent}
              onBlurCapture={e => e.currentTarget.style.borderColor = D.border}
            >
              <input
                ref={inputRef}
                value={input}
                onChange={e => setInput(e.target.value)}
                onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); submit(); } }}
                placeholder="Ask the System Manager anything about this app…"
                style={{
                  flex: 1, border: "none", outline: "none", background: "transparent",
                  fontFamily: mono, fontSize: 13, color: D.text,
                }}
              />
              {loading && (
                <button onClick={() => { abortRef.current = true; abortCtrlRef.current?.abort(); }}
                  style={{ background: "none", border: `1px solid ${D.red}`, borderRadius: 999, padding: "7px 16px", fontFamily: mono, fontSize: 11, color: D.red, cursor: "pointer" }}>
                  ◼ Stop
                </button>
              )}
              <button onClick={() => submit()} disabled={!input.trim() || loading} style={{
                background: input.trim() && !loading ? D.accent : D.border,
                color: "#fff", border: "none", borderRadius: 999,
                padding: "8px 22px", fontFamily: mono, fontSize: 11,
                cursor: input.trim() && !loading ? "pointer" : "default",
                transition: "background 0.15s", flexShrink: 0,
              }}>Send</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}