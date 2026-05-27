# Outlook MCP Debug & Fix Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Fix all critical and moderate bugs in claude-outlook-mcp so that email read/search/send, calendar, and contacts operations work reliably across all folders and with any content.

**Architecture:** AppleScript bridge via `run-applescript`. Core fixes: replace fragile record-regex parsing with pipe-delimiter parsing, fix folder access to use string-name lookup instead of identifier injection, normalize sanitization across all functions, remove dead code, fix date zero-padding.

**Tech Stack:** Bun, TypeScript, `run-applescript`, `@modelcontextprotocol/sdk ^1.5.0`, Microsoft Outlook for macOS AppleScript dictionary

---

## File Structure

| File | Action | Responsibility |
|------|--------|---------------|
| `index.ts` | Modify | All fixes in-place (single-file project) |
| `index.test.ts` | Create | Unit tests for `parseDelimited` and `formatAppleScriptDate` |

---

## Bug Summary (what we're fixing)

| # | Severity | Location | Issue |
|---|----------|----------|-------|
| A | Critical | `getUnreadEmails`, `searchEmails` | `set theFolder to ${name}` injects folder name as AS identifier — only `inbox` works |
| B | Critical | All result parsers | `result.match(/\{([^}]+)\}/g)` breaks when any field contains `{` or `}` |
| C | Critical | `searchEvents`, `createEvent`, `searchContacts` | Raw `.replace(/"/g, '\\"')` instead of `sanitizeAS()` — injection vectors |
| D | Moderate | `checkOutlookAccess` | Launch code is **unreachable** — throws immediately if Outlook not running, never tries to start it |
| E | Moderate | `readEmails` | Splits on `", "` — breaks for subjects/senders containing commas |
| J | Moderate | `getMailFolders` line 767 | Same `result.split(", ")` bug — folder names with commas split incorrectly |
| F | Moderate | `searchEvents` | Scans entire calendar with no date bounds — slow on large calendars |
| G | Minor | `createEvent` | Date format `"5/7/2026 9:5:3"` — no zero-padding, some Outlook versions reject |
| H | Minor | `checkAttachmentPath`, `debugSendEmailWithAttachment` | Dead code — unreachable from MCP handler |
| I | Minor | `checkAttachmentPath` | `require('fs')` in `"type": "module"` package |

---

## Task 1: Add unit tests (TDD scaffold)

**Files:**
- Create: `index.test.ts`

- [ ] **Step 1: Create test file**

```typescript
// index.test.ts
import { describe, test, expect } from "bun:test";
import { parseDelimited, formatAppleScriptDate } from "./index";

describe("parseDelimited", () => {
  test("parses simple email records", () => {
    const input = "Hello World|||john@example.com|||2026-05-07|||Preview text\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result).toEqual([{
      subject: "Hello World",
      sender: "john@example.com",
      dateSent: "2026-05-07",
      content: "Preview text"
    }]);
  });

  test("handles curly braces in subject (the old bug)", () => {
    const input = "{urgent} meeting {today}|||boss@corp.com|||2026-05-07|||See body\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result[0].subject).toBe("{urgent} meeting {today}");
  });

  test("handles multiple records", () => {
    const input = "Email A|||a@b.com|||date1|||preview1\nEmail B|||c@d.com|||date2|||preview2\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result).toHaveLength(2);
    expect(result[1].subject).toBe("Email B");
  });

  test("skips empty lines", () => {
    const input = "Email A|||a@b.com|||date1|||preview1\n\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result).toHaveLength(1);
  });

  test("handles missing fields gracefully", () => {
    const input = "Only Subject\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result[0].sender).toBe("");
    expect(result[0].content).toBe("");
  });

  test("handles commas in subject/sender (the old readEmails bug)", () => {
    const input = "Smith, John — Meeting|||Smith, John <j@example.com>|||2026-05-07|||body\n";
    const result = parseDelimited(input, ["subject", "sender", "dateSent", "content"]);
    expect(result[0].subject).toBe("Smith, John — Meeting");
    expect(result[0].sender).toBe("Smith, John <j@example.com>");
  });
});

describe("formatAppleScriptDate", () => {
  test("zero-pads single-digit hours and minutes", () => {
    const d = new Date(2026, 4, 7, 9, 5, 3); // May 7 09:05:03
    expect(formatAppleScriptDate(d)).toBe("5/7/2026 09:05:03");
  });

  test("leaves double-digit values unchanged", () => {
    const d = new Date(2026, 4, 7, 14, 30, 45);
    expect(formatAppleScriptDate(d)).toBe("5/7/2026 14:30:45");
  });

  test("handles midnight", () => {
    const d = new Date(2026, 4, 7, 0, 0, 0);
    expect(formatAppleScriptDate(d)).toBe("5/7/2026 00:00:00");
  });
});
```

- [ ] **Step 2: Run tests — confirm they fail**

```bash
cd /Users/fee4jk/Documents/GITHUB_HELIOS516/forks/claude-outlook-mcp
bun test
```

Expected: FAIL — `parseDelimited` and `formatAppleScriptDate` not exported yet

- [ ] **Step 3: Commit test scaffold**

```bash
git add index.test.ts
git commit -m "test: add failing unit tests for parseDelimited and formatAppleScriptDate"
```

---

## Task 2: Add `parseDelimited` and `formatAppleScriptDate` helpers

These are the two new exported helpers. `parseDelimited` replaces all record-regex parsing. `formatAppleScriptDate` fixes zero-padding.

**Files:**
- Modify: `index.ts` — insert after line 20 (after existing sanitizer functions)

- [ ] **Step 1: Add helpers to `index.ts` after the sanitizer block**

In `index.ts`, find this block (ends around line 20):
```typescript
function sanitizeASPath(value: string): string {
  return (value ?? '').replace(/[^a-zA-Z0-9 /._\-]/g, '');
}
```

Insert immediately after it:

```typescript
export function parseDelimited(result: string, fields: string[]): Record<string, string>[] {
  return result.trim().split('\n').filter(Boolean).map(line => {
    const values = line.split('|||');
    return Object.fromEntries(fields.map((f, i) => [f, (values[i] ?? '').trim()]));
  });
}

export function formatAppleScriptDate(d: Date): string {
  const pad = (n: number) => n.toString().padStart(2, '0');
  return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}
```

- [ ] **Step 2: Run tests — confirm they now pass**

```bash
bun test
```

Expected: All 9 tests PASS

- [ ] **Step 3: Commit**

```bash
git add index.ts
git commit -m "feat: add parseDelimited and formatAppleScriptDate helpers; tests pass"
```

---

## Task 3: Fix `checkOutlookAccess` — remove redundant check, add launch retry

**Files:**
- Modify: `index.ts:187-232`

- [ ] **Step 1: Replace the entire `checkOutlookAccess` function**

Find and replace the function (lines ~187–232):

```typescript
async function checkOutlookAccess(): Promise<void> {
  const isRunning = await runAppleScript(`
    tell application "System Events"
      return (application process "Microsoft Outlook" exists) as string
    end tell
  `);

  if (isRunning === "true") return;

  console.error("[checkOutlookAccess] Launching Microsoft Outlook...");
  await runAppleScript(`tell application "Microsoft Outlook" to activate`);

  for (let attempt = 0; attempt < 5; attempt++) {
    await new Promise(r => setTimeout(r, 1000));
    const ready = await runAppleScript(`
      tell application "System Events"
        return (application process "Microsoft Outlook" exists) as string
      end tell
    `);
    if (ready === "true") {
      console.error("[checkOutlookAccess] Outlook launched successfully");
      return;
    }
  }

  throw new Error("Microsoft Outlook did not launch within 5 seconds. Please start it manually.");
}
```

- [ ] **Step 2: Verify no TypeScript errors**

```bash
bun run --check index.ts 2>&1 || true
```

Expected: No errors

- [ ] **Step 3: Commit**

```bash
git add index.ts
git commit -m "fix: checkOutlookAccess - remove duplicate check, add launch retry with 5s timeout"
```

---

## Task 4: Fix `getUnreadEmails` — folder lookup + delimiter parsing

Fixes bugs A and B for this function.

**Files:**
- Modify: `index.ts:239-335`

- [ ] **Step 1: Replace `getUnreadEmails`**

```typescript
async function getUnreadEmails(folder: string = "Inbox", limit: number = 10): Promise<any[]> {
  console.error(`[getUnreadEmails] folder: ${folder}, limit: ${limit}`);
  await checkOutlookAccess();

  const safeFolder = sanitizeASFolder(folder.toLowerCase());
  const script = `
    tell application "Microsoft Outlook"
      try
        set theFolder to inbox
        if "${safeFolder}" is not "" and "${safeFolder}" is not "inbox" then
          repeat with f in mail folders
            if (name of f as string) is "${safeFolder}" then
              set theFolder to f
              exit repeat
            end if
          end repeat
        end if

        set output to ""
        set i to 0
        repeat with theMsg in (messages of theFolder)
          if read status of theMsg is false then
            set i to i + 1
            set msgSubject to subject of theMsg as string
            set msgSender to sender of theMsg as string
            set msgDate to (time sent of theMsg) as string
            try
              set msgPreview to content of theMsg as string
              if (length of msgPreview) > 300 then set msgPreview to (text 1 thru 300 of msgPreview) & "..."
            on error
              set msgPreview to "[Content unavailable]"
            end try
            set output to output & msgSubject & "|||" & msgSender & "|||" & msgDate & "|||" & msgPreview & linefeed
            if i >= ${limit} then exit repeat
          end if
        end repeat
        return output
      on error errMsg
        return "ERROR:" & errMsg
      end try
    end tell
  `;

  const result = await runAppleScript(script);
  if (result.startsWith("ERROR:")) throw new Error(result.slice(6));
  return parseDelimited(result, ["subject", "sender", "dateSent", "content"]);
}
```

- [ ] **Step 2: Commit**

```bash
git add index.ts
git commit -m "fix: getUnreadEmails - string-based folder lookup, delimiter parsing"
```

---

## Task 5: Fix `searchEmails` — folder lookup + delimiter parsing + sanitizeAS

**Files:**
- Modify: `index.ts:338-434`

- [ ] **Step 1: Replace `searchEmails`**

```typescript
async function searchEmails(searchTerm: string, folder: string = "Inbox", limit: number = 10): Promise<any[]> {
  console.error(`[searchEmails] term: "${searchTerm}", folder: ${folder}, limit: ${limit}`);
  await checkOutlookAccess();

  const safeFolder = sanitizeASFolder(folder.toLowerCase());
  const safeTerm = sanitizeAS(searchTerm);
  const script = `
    tell application "Microsoft Outlook"
      try
        set theFolder to inbox
        if "${safeFolder}" is not "" and "${safeFolder}" is not "inbox" then
          repeat with f in mail folders
            if (name of f as string) is "${safeFolder}" then
              set theFolder to f
              exit repeat
            end if
          end repeat
        end if

        set output to ""
        set i to 0
        repeat with theMsg in (messages of theFolder)
          set msgSubject to subject of theMsg as string
          set msgContent to ""
          try
            set msgContent to content of theMsg as string
          end try
          if (msgSubject contains "${safeTerm}") or (msgContent contains "${safeTerm}") then
            set i to i + 1
            set msgSender to sender of theMsg as string
            set msgDate to (time sent of theMsg) as string
            set msgPreview to msgContent
            if (length of msgPreview) > 300 then set msgPreview to (text 1 thru 300 of msgPreview) & "..."
            set output to output & msgSubject & "|||" & msgSender & "|||" & msgDate & "|||" & msgPreview & linefeed
            if i >= ${limit} then exit repeat
          end if
        end repeat
        return output
      on error errMsg
        return "ERROR:" & errMsg
      end try
    end tell
  `;

  const result = await runAppleScript(script);
  if (result.startsWith("ERROR:")) throw new Error(result.slice(6));
  return parseDelimited(result, ["subject", "sender", "dateSent", "content"]);
}
```

- [ ] **Step 2: Commit**

```bash
git add index.ts
git commit -m "fix: searchEmails - string folder lookup, sanitizeAS, delimiter parsing"
```

---

## Task 6: Fix `readEmails` — comma-split parsing

**Files:**
- Modify: `index.ts:775-849`

- [ ] **Step 1: Replace `readEmails`**

```typescript
async function readEmails(folder: string = "Inbox", limit: number = 10): Promise<any[]> {
  console.error(`[readEmails] folder: ${folder}, limit: ${limit}`);
  await checkOutlookAccess();

  const safeFolder = sanitizeASFolder(folder.toLowerCase());
  const script = `
    tell application "Microsoft Outlook"
      try
        set theFolder to inbox
        if "${safeFolder}" is not "" and "${safeFolder}" is not "inbox" then
          repeat with f in mail folders
            if (name of f as string) is "${safeFolder}" then
              set theFolder to f
              exit repeat
            end if
          end repeat
        end if

        set output to ""
        set i to 0
        repeat with theMsg in (messages of theFolder)
          if i >= ${limit} then exit repeat
          try
            set msgSubject to subject of theMsg as string
            set msgSender to sender of theMsg as string
            set msgDate to (time sent of theMsg) as string
            set output to output & msgSubject & "|||" & msgSender & "|||" & msgDate & "|||[Simple mode]" & linefeed
            set i to i + 1
          end try
        end repeat
        return output
      on error errMsg
        return "ERROR:" & errMsg
      end try
    end tell
  `;

  const result = await runAppleScript(script);
  if (result.startsWith("ERROR:")) throw new Error(result.slice(6));
  return parseDelimited(result, ["subject", "sender", "dateSent", "content"]);
}
```

- [ ] **Step 2: Commit**

```bash
git add index.ts
git commit -m "fix: readEmails - string folder lookup, delimiter parsing (drops comma-split)"
```

---

## Task 7: Fix `getTodayEvents` and `getUpcomingEvents` — parsing

**Files:**
- Modify: `index.ts:856-1019`

- [ ] **Step 1: Replace `getTodayEvents`**

```typescript
async function getTodayEvents(limit: number = 10): Promise<any[]> {
  console.error(`[getTodayEvents] limit: ${limit}`);
  await checkOutlookAccess();

  const script = `
    tell application "Microsoft Outlook"
      set theCalendar to default calendar
      set todayDate to current date
      set startOfDay to todayDate - (time of todayDate)
      set endOfDay to startOfDay + 1 * days

      set output to ""
      set i to 0
      set eventList to events of theCalendar whose start time >= startOfDay and start time < endOfDay
      repeat with theEvent in eventList
        if i >= ${limit} then exit repeat
        set evtSubject to subject of theEvent as string
        set evtStart to (start time of theEvent) as string
        set evtEnd to (end time of theEvent) as string
        try
          set evtLocation to location of theEvent as string
        on error
          set evtLocation to ""
        end try
        set output to output & evtSubject & "|||" & evtStart & "|||" & evtEnd & "|||" & evtLocation & linefeed
        set i to i + 1
      end repeat
      return output
    end tell
  `;

  const result = await runAppleScript(script);
  return parseDelimited(result, ["subject", "start", "end", "location"]);
}
```

- [ ] **Step 2: Replace `getUpcomingEvents`**

```typescript
async function getUpcomingEvents(days: number = 7, limit: number = 10): Promise<any[]> {
  console.error(`[getUpcomingEvents] days: ${days}, limit: ${limit}`);
  await checkOutlookAccess();

  const script = `
    tell application "Microsoft Outlook"
      set theCalendar to default calendar
      set todayDate to current date
      set startOfDay to todayDate - (time of todayDate)
      set endDate to startOfDay + ${days} * days

      set output to ""
      set i to 0
      set eventList to events of theCalendar whose start time >= todayDate and start time < endDate
      repeat with theEvent in eventList
        if i >= ${limit} then exit repeat
        set evtSubject to subject of theEvent as string
        set evtStart to (start time of theEvent) as string
        set evtEnd to (end time of theEvent) as string
        try
          set evtLocation to location of theEvent as string
        on error
          set evtLocation to ""
        end try
        set output to output & evtSubject & "|||" & evtStart & "|||" & evtEnd & "|||" & evtLocation & linefeed
        set i to i + 1
      end repeat
      return output
    end tell
  `;

  const result = await runAppleScript(script);
  return parseDelimited(result, ["subject", "start", "end", "location"]);
}
```

- [ ] **Step 3: Commit**

```bash
git add index.ts
git commit -m "fix: getTodayEvents + getUpcomingEvents - delimiter parsing, remove record regex"
```

---

## Task 8: Fix `searchEvents` — sanitizeAS + date bounds + parsing

**Files:**
- Modify: `index.ts:1022-1100`

- [ ] **Step 1: Replace `searchEvents`**

```typescript
async function searchEvents(searchTerm: string, limit: number = 10): Promise<any[]> {
  console.error(`[searchEvents] term: "${searchTerm}", limit: ${limit}`);
  await checkOutlookAccess();

  const safeTerm = sanitizeAS(searchTerm);
  const script = `
    tell application "Microsoft Outlook"
      set theCalendar to default calendar
      set nowDate to current date
      set rangeStart to nowDate - (365 * days)
      set rangeEnd to nowDate + (365 * days)

      set output to ""
      set i to 0
      set eventList to events of theCalendar whose start time >= rangeStart and start time <= rangeEnd
      repeat with theEvent in eventList
        if i >= ${limit} then exit repeat
        set evtSubject to subject of theEvent as string
        try
          set evtLocation to location of theEvent as string
        on error
          set evtLocation to ""
        end try
        if (evtSubject contains "${safeTerm}") or (evtLocation contains "${safeTerm}") then
          set evtStart to (start time of theEvent) as string
          set evtEnd to (end time of theEvent) as string
          set output to output & evtSubject & "|||" & evtStart & "|||" & evtEnd & "|||" & evtLocation & linefeed
          set i to i + 1
        end if
      end repeat
      return output
    end tell
  `;

  const result = await runAppleScript(script);
  return parseDelimited(result, ["subject", "start", "end", "location"]);
}
```

- [ ] **Step 2: Commit**

```bash
git add index.ts
git commit -m "fix: searchEvents - sanitizeAS, ±1yr date bounds, delimiter parsing"
```

---

## Task 9: Fix `createEvent` — sanitizeAS throughout + zero-padded dates

**Files:**
- Modify: `index.ts:1103-1163`

- [ ] **Step 1: Replace `createEvent`**

```typescript
async function createEvent(
  subject: string,
  start: string,
  end: string,
  location?: string,
  body?: string,
  attendees?: string
): Promise<string> {
  console.error(`[createEvent] "${subject}", ${start} → ${end}`);
  await checkOutlookAccess();

  const startDate = new Date(start);
  const endDate = new Date(end);

  if (isNaN(startDate.getTime()) || isNaN(endDate.getTime())) {
    throw new Error("Invalid start or end date. Use ISO 8601 format (e.g. 2026-05-07T14:30:00).");
  }

  const formattedStart = formatAppleScriptDate(startDate);
  const formattedEnd = formatAppleScriptDate(endDate);

  const escapedSubject = sanitizeAS(subject);
  const locationClause = location ? `, location:"${sanitizeAS(location)}"` : '';
  const bodyClause = body ? `, content:"${sanitizeAS(body)}"` : '';

  const attendeeScript = attendees
    ? attendees.split(',').map(email => {
        const safe = sanitizeAS(email.trim());
        return `make new attendee at newEvent with properties {email address:"${safe}"}`;
      }).join('\n      ')
    : '';

  const script = `
    tell application "Microsoft Outlook"
      set theCalendar to default calendar
      set newEvent to make new calendar event at theCalendar with properties {¬
        subject:"${escapedSubject}", ¬
        start time:date "${formattedStart}", ¬
        end time:date "${formattedEnd}"${locationClause}${bodyClause}}
      ${attendeeScript}
      save newEvent
      return "Event created successfully"
    end tell
  `;

  const result = await runAppleScript(script);
  if (result.includes("Error:")) throw new Error(result);
  return result;
}
```

- [ ] **Step 2: Commit**

```bash
git add index.ts
git commit -m "fix: createEvent - sanitizeAS throughout, formatAppleScriptDate for zero-padding"
```

---

## Task 10: Fix `listContacts` and `searchContacts` — sanitizeAS + parsing

**Files:**
- Modify: `index.ts:1170-1457`

- [ ] **Step 1: Replace `listContacts`**

```typescript
async function listContacts(limit: number = 20): Promise<any[]> {
  console.error(`[listContacts] limit: ${limit}`);
  await checkOutlookAccess();

  const script = `
    tell application "Microsoft Outlook"
      set output to ""
      set i to 0
      repeat with theContact in contacts
        if i >= ${limit} then exit repeat
        try
          set contactName to full name of theContact as string
          set contactEmail to ""
          set contactPhone to ""
          try
            set emailList to email addresses of theContact
            if (count of emailList) > 0 then
              set contactEmail to (address of item 1 of emailList) as string
            end if
          end try
          try
            set phoneList to phones of theContact
            if (count of phoneList) > 0 then
              set contactPhone to (formatted dial string of item 1 of phoneList) as string
            end if
          end try
          set output to output & contactName & "|||" & contactEmail & "|||" & contactPhone & linefeed
          set i to i + 1
        end try
      end repeat
      return output
    end tell
  `;

  const result = await runAppleScript(script);
  return parseDelimited(result, ["name", "email", "phone"]);
}
```

- [ ] **Step 2: Replace `searchContacts`**

```typescript
async function searchContacts(searchTerm: string, limit: number = 10): Promise<any[]> {
  console.error(`[searchContacts] term: "${searchTerm}", limit: ${limit}`);
  await checkOutlookAccess();

  const safeTerm = sanitizeAS(searchTerm);
  const script = `
    tell application "Microsoft Outlook"
      set output to ""
      set i to 0
      repeat with theContact in contacts
        if i >= ${limit} then exit repeat
        try
          set contactName to full name of theContact as string
          if contactName contains "${safeTerm}" then
            set contactEmail to ""
            set contactPhone to ""
            try
              set emailList to email addresses of theContact
              if (count of emailList) > 0 then
                set contactEmail to (address of item 1 of emailList) as string
              end if
            end try
            try
              set phoneList to phones of theContact
              if (count of phoneList) > 0 then
                set contactPhone to (formatted dial string of item 1 of phoneList) as string
              end if
            end try
            set output to output & contactName & "|||" & contactEmail & "|||" & contactPhone & linefeed
            set i to i + 1
          end if
        end try
      end repeat
      return output
    end tell
  `;

  const result = await runAppleScript(script);
  return parseDelimited(result, ["name", "email", "phone"]);
}
```

- [ ] **Step 3: Commit**

```bash
git add index.ts
git commit -m "fix: listContacts + searchContacts - sanitizeAS, delimiter parsing, remove fallback"
```

---

## Task 11: Remove dead code + verify no `require()`

**Files:**
- Modify: `index.ts` — delete `checkAttachmentPath` (lines ~436–462) and `debugSendEmailWithAttachment` (lines ~464–524)

- [ ] **Step 1: Delete both dead functions from `index.ts`**

Remove the entire `checkAttachmentPath` function and the entire `debugSendEmailWithAttachment` function. Neither is called from any MCP handler.

- [ ] **Step 2: Scan for remaining `require()` calls**

```bash
grep -n "require(" /Users/fee4jk/Documents/GITHUB_HELIOS516/forks/claude-outlook-mcp/index.ts
```

Expected: No output. If any remain, convert to ESM `import` at the top of the file.

- [ ] **Step 3: Run type check**

```bash
bun run --check index.ts 2>&1 || true
```

Expected: Clean output (no errors)

- [ ] **Step 4: Commit**

```bash
git add index.ts
git commit -m "chore: remove dead code (checkAttachmentPath, debugSendEmailWithAttachment); no require() in ESM"
```

---

## Task 12: Final tests + integration smoke test

- [ ] **Step 1: Run full unit test suite**

```bash
cd /Users/fee4jk/Documents/GITHUB_HELIOS516/forks/claude-outlook-mcp
bun test
```

Expected: All 9 tests PASS

- [ ] **Step 2: Verify server starts cleanly**

```bash
timeout 5 bun run index.ts 2>&1 || true
```

Expected output includes:
```
Starting Outlook MCP server...
Initializing Outlook MCP server transport...
Connecting to transport...
Outlook MCP Server running on stdio
```

No crash on startup.

- [ ] **Step 3: Integration test — folders (no Outlook content needed)**

In Claude Code, call:
```json
{"tool": "outlook_mail", "args": {"operation": "folders"}}
```

Expected: Returns a list of folder names (e.g. `Inbox, Sent Items, Drafts, ...`), no AppleScript error.

- [ ] **Step 4: Integration test — non-inbox folder (the root bug)**

```json
{"tool": "outlook_mail", "args": {"operation": "read", "folder": "Sent Items", "limit": 3}}
```

Expected: Returns emails from Sent Items. Before this fix, this would have returned an AppleScript error or fallen back to inbox.

- [ ] **Step 5: Integration test — unread emails**

```json
{"tool": "outlook_mail", "args": {"operation": "unread", "limit": 5}}
```

Expected: Returns ≤5 unread emails with subject, sender, date, preview. No `{` or `}` in field values causes corruption.

- [ ] **Step 6: Integration test — calendar today**

```json
{"tool": "outlook_calendar", "args": {"operation": "today"}}
```

Expected: Returns today's events or "No events found for today".

- [ ] **Step 7: Integration test — contacts list**

```json
{"tool": "outlook_contacts", "args": {"operation": "list", "limit": 5}}
```

Expected: Returns ≤5 contacts with name, email, phone fields.

- [ ] **Step 8: Final commit + push**

```bash
git push origin main
```

Then pull on workmac if needed per WF-5.

---

## Self-Review

**Spec coverage:**

| Bug | Tasks |
|-----|-------|
| A: Folder identifier injection | Tasks 4, 5, 6 |
| B: Record-regex parser | Tasks 2, 4, 5, 6, 7, 8, 9, 10 |
| C: Sanitization inconsistency | Tasks 5, 8, 9, 10 |
| D: checkOutlookAccess redundancy + no launch wait | Task 3 |
| E: readEmails comma-split | Task 6 |
| F: searchEvents no date bounds | Task 8 |
| G: createEvent date zero-padding | Tasks 2, 9 |
| H: Dead code | Task 11 |
| I: require() in ESM | Task 11 |

**Placeholder scan:** No TBDs, no "add appropriate handling", no "similar to Task N". All steps contain actual code.

**Type consistency:**
- `parseDelimited` — exported in Task 2, imported in `index.test.ts` Task 1, called in Tasks 4–10
- `formatAppleScriptDate` — exported in Task 2, imported in test, called in Task 9
- `checkOutlookAccess` — changed return type `Promise<boolean>` → `Promise<void>` in Task 3; all call sites use `await checkOutlookAccess()` with no return-value check, so fully compatible
- `sanitizeAS`, `sanitizeASFolder` — pre-existing, unchanged signature
