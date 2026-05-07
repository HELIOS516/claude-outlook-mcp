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
