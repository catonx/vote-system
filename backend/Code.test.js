const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const path = require("node:path");

const source = fs.readFileSync(path.join(__dirname, "Code.gs"), "utf8");
const contextHeaders = [
  "context_id", "title", "options", "created_at", "ends_at", "attendance",
  "verifications", "is_group", "parent_context_id", "is_multiple", "is_limited",
  "max_choices", "default_image", "attendance_context_id"
];
const voteHeaders = ["vote_id", "contextId", "token", "choice", "timestamp", "fingerprint", "voters"];

class Sheet {
  constructor(rows) {
    this.rows = rows.map(row => [...row]);
  }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return Math.max(...this.rows.map(row => row.length), 0); }
  getDataRange() { return this.getRange(1, 1, this.getLastRow(), this.getLastColumn()); }
  getRange(row, column, height = 1, width = 1) {
    return {
      getValues: () => Array.from({ length: height }, (_, r) =>
        Array.from({ length: width }, (_, c) => this.rows[row - 1 + r]?.[column - 1 + c] ?? "")),
      getValue: () => this.rows[row - 1]?.[column - 1] ?? "",
      setValue: value => { this.rows[row - 1][column - 1] = value; },
      setValues: values => values.forEach((items, r) => {
        while (this.rows.length < row + r) this.rows.push([]);
        items.forEach((value, c) => { this.rows[row - 1 + r][column - 1 + c] = value; });
      })
    };
  }
  appendRow(row) { this.rows.push([...row]); }
  deleteRow(row) { this.rows.splice(row - 1, 1); }
}

function fixture() {
  let now = Date.parse("2026-01-01T10:00:00Z");
  let uuid = 0;
  const endAttendance = "2026-01-01T11:00:00Z";
  const endVote = "2026-01-01T12:00:00Z";
  const row = (id, attendance, group, parent, attendanceId) => [
    id, id, JSON.stringify([{ name: attendance ? "Hadir" : "A" }]), "", attendance ? endAttendance : endVote,
    attendance, false, group, parent, false, false, "", true, attendanceId
  ];
  const sheets = {
    Contexts: new Sheet([contextHeaders, row("attendance", true, false, "", ""),
      row("other-attendance", true, false, "", ""), row("vote", false, false, "", "attendance"),
      row("group", false, true, "", "attendance"), row("child1", false, false, "group", ""),
      row("child2", false, false, "group", "")]),
    Votes: new Sheet([voteHeaders]),
    Tokens: new Sheet([["Token", "Identifier"], ["alice", "Alice"], ["bob", "Bob"]]),
    MasterKeys: new Sheet([["key"], ["admin"]])
  };
  const spreadsheet = {
    getSheetByName: name => sheets[name] || null,
    insertSheet: name => (sheets[name] = new Sheet([])),
    getSpreadsheetTimeZone: () => "UTC"
  };
  class Clock extends Date {
    constructor(...args) { super(...(args.length ? args : [now])); }
    static now() { return now; }
  }
  const sandbox = {
    Date: Clock, SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet, getActive: () => spreadsheet, flush() {} },
    Utilities: { getUuid: () => `id-${++uuid}`, formatDate: date => date.toISOString() },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Logger: { log() {} }
  };
  vm.createContext(sandbox);
  vm.runInContext(source, sandbox);
  return {
    sheets,
    act: (action, data) => sandbox.handleAction(action, data),
    setTime: value => { now = Date.parse(value); }
  };
}

const vote = { contextId: "vote", token: "alice", choice: "A" };
const groupVote = {
  parentContextId: "group", token: "alice",
  answers: [{ contextId: "child1", choice: "A" }, { contextId: "child2", choice: "A" }]
};

test("voting starts after attendance closes; missed or unrelated attendance cannot vote", () => {
  const { act, sheets, setTime } = fixture();
  assert.equal(act("getVoteStatus", vote).code, "ATTENDANCE_IN_PROGRESS");
  assert.equal(act("submitVote", vote).code, "ATTENDANCE_IN_PROGRESS");
  assert.equal(act("submitGroupVote", groupVote).code, "ATTENDANCE_IN_PROGRESS");
  assert.equal(act("submitAttendance", { contextId: "other-attendance", token: "alice" }).success, true);
  setTime("2026-01-01T11:00:00Z");
  assert.equal(act("submitAttendance", { contextId: "attendance", token: "alice" }).code, "SESSION_ENDED");
  const status = act("getVoteStatus", vote);
  assert.equal(status.code, "ATTENDANCE_REQUIRED");
  assert.equal(status.message, "Anda belum melakukan absensi, dan sesi absensi telah berakhir. Voting hanya dapat dilakukan oleh peserta yang sudah melakukan absensi.");
  assert.equal(act("submitVote", vote).code, "ATTENDANCE_REQUIRED");
  assert.equal(act("submitGroupVote", groupVote).code, "ATTENDANCE_REQUIRED");
  assert.equal(act("submitVote", { ...vote, contextId: "child1" }).code, "ATTENDANCE_REQUIRED");
  assert.equal(sheets.Votes.getLastRow(), 2);
});

test("attendance from the linked session enables individual and group voting after closure", () => {
  const { act, sheets, setTime } = fixture();
  assert.equal(act("submitAttendance", { contextId: "attendance", token: "alice" }).success, true);
  assert.equal(act("submitAttendance", { contextId: "attendance", token: " alice " }).code, "ATTENDANCE_ALREADY_RECORDED");
  setTime("2026-01-01T11:00:00Z");
  assert.equal(act("getVoteStatus", vote).submitted, false);
  assert.equal(act("submitVote", vote).success, true);
  assert.equal(act("submitVote", { ...vote, token: " alice " }).code, "TOKEN_ALREADY_USED");
  assert.equal(act("submitGroupVote", groupVote).success, true);
  assert.equal(sheets.Votes.getLastRow(), 5);
  assert.equal(act("submitVote", { ...vote, token: "bob", contextId: "child1" }).code, "ATTENDANCE_REQUIRED");
});

test("voting without a linked attendance session works immediately; invalid links are rejected", () => {
  const { act, sheets } = fixture();
  const contexts = act("getContexts", {}).contexts;
  assert.equal(contexts.find(context => context.id === "child1").attendance_context_id, "attendance");
  assert.equal(contexts.find(context => context.id === "child1").starts_at, "2026-01-01T11:00:00.000Z");
  const created = act("createContext", { adminKey: "admin", title: "New", endsAt: "2026-01-01T12:00:00Z", options: '[{"name":"A"}]' });
  assert.equal(created.success, true);
  assert.equal(sheets.Contexts.rows.at(-1)[13], "");
  const open = act("getContexts", {}).contexts.find(context => context.id === created.contextId);
  assert.equal(open.attendance_context_id, "");
  assert.equal(open.starts_at, "");
  assert.equal(act("getVoteStatus", { contextId: created.contextId, token: "bob" }).submitted, false);
  assert.equal(act("submitVote", { contextId: created.contextId, token: "bob", choice: "A" }).success, true);
  sheets.Contexts.rows[4][13] = "missing";
  assert.equal(act("submitVote", { ...vote, contextId: "child1" }).code, "ATTENDANCE_NOT_CONFIGURED");
  assert.equal(act("submitGroupVote", groupVote).code, "ATTENDANCE_NOT_CONFIGURED");
});

test("attendance-only sessions are created without requirement and cannot take votes", () => {
  const { act, sheets } = fixture();
  const created = act("createContext", { adminKey: "admin", title: "Absen", endsAt: "2026-01-01T12:00:00Z", attendance: true, options: '[{"name":"Hadir"}]', attendanceContextId: "attendance" });
  assert.equal(created.success, true);
  assert.equal(sheets.Contexts.rows.at(-1)[13], "");
  assert.equal(act("submitVote", { contextId: created.contextId, token: "alice", choice: "Hadir" }).code, "ATTENDANCE_ONLY");
});

test("admin must configure a valid attendance session and a later voting deadline", () => {
  const { act, sheets } = fixture();
  const base = { adminKey: "admin", title: "New", endsAt: "2026-01-01T12:00:00Z" };
  assert.equal(act("createContext", { ...base, attendanceContextId: "vote" }).code, "ATTENDANCE_NOT_CONFIGURED");
  assert.equal(act("createContext", { ...base, attendanceContextId: "attendance", endsAt: "2026-01-01T11:00:00Z" }).code, "INVALID_END_TIME");
  const group = act("createContext", { ...base, isGroup: true, attendanceContextId: "attendance" });
  assert.equal(group.success, true);
  const child = act("createContext", { ...base, parentContextId: group.contextId });
  assert.equal(child.success, true);
  assert.equal(sheets.Contexts.rows.at(-1)[13], "");
  const result = act("getContexts", {}).contexts.find(context => context.id === child.contextId);
  assert.equal(result.attendance_context_id, "attendance");
  sheets.Contexts.rows[0][13] = "";
  assert.equal(act("createContext", { ...base, attendanceContextId: "attendance" }).code, "ATTENDANCE_COLUMN_MISSING");
});

test("attendance cannot be deleted without admin authorization", () => {
  const { act, sheets } = fixture();
  const attendance = act("submitAttendance", { contextId: "attendance", token: "alice" });
  assert.equal(act("deleteVote", { voteId: attendance.voteId }).code, "INVALID_ADMIN_KEY");
  assert.equal(sheets.Votes.getLastRow(), 2);
  assert.equal(act("deleteVote", { voteId: attendance.voteId, adminKey: "admin" }).success, true);
  assert.equal(sheets.Votes.getLastRow(), 1);
});
