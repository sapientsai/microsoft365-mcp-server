import { afterEach, describe, expect, it, vi } from "vitest"

import { auditParams, auditParamsMode, auditPath, auditToolCall } from "../src/utils/audit"

const BODY = "<p>Quarterly numbers are attached. Please keep this between us.</p>"
const SUBJECT = "Confidential: Q3 board pack"

const draftParams = {
  to: "pat@example.com, sam@example.com",
  cc: "lee@example.com",
  subject: SUBJECT,
  body: BODY,
  importance: "high",
  mailbox: "shared@example.com",
}

// Everything the console was asked to print, whichever method the logger picked.
const captureConsole = (): (() => string) => {
  const spies = (["log", "info", "warn", "error", "debug", "trace"] as const).map((m) =>
    vi.spyOn(console, m).mockImplementation(() => undefined),
  )
  return () =>
    spies
      .flatMap((s) => s.mock.calls.flat())
      .map((a) => (typeof a === "string" ? a : JSON.stringify(a)))
      .join("\n")
}

describe("audit log parameters", () => {
  afterEach(() => {
    vi.restoreAllMocks()
    vi.unstubAllEnvs()
  })

  it("defaults to metadata, and only `full` turns on full values", () => {
    expect(auditParamsMode({})).toBe("metadata")
    expect(auditParamsMode({ MS365_AUDIT_LOG_PARAMS: "Full " })).toBe("full")
    expect(auditParamsMode({ MS365_AUDIT_LOG_PARAMS: "yes" })).toBe("metadata")
  })

  it("logs a create_draft call without its body, subject or recipients", () => {
    vi.stubEnv("MS365_AUDIT_LOG_PARAMS", "")
    const printed = captureConsole()

    auditToolCall("create_draft", draftParams)

    const out = printed()
    expect(out).toContain("create_draft")
    for (const secret of [BODY, "Quarterly numbers", SUBJECT, "Q3 board", "pat@example.com", "lee@example.com"]) {
      expect(out).not.toContain(secret)
    }
    expect(out).toContain(`<${BODY.length} chars>`)
    expect(out).toContain("shared@example.com")
  })

  it("records values for safe keys and ids, and the shape of everything else", () => {
    expect(
      auditParams(
        {
          message_id: "AAMkAD==",
          top: 25,
          dry_run: true,
          folder: "inbox",
          query: "from:pat merger",
          message_ids: ["a", "b", "c"],
          parameters: { a: 1, b: 2 },
          body: undefined,
        },
        "metadata",
      ),
    ).toEqual({
      message_id: "AAMkAD==",
      top: 25,
      dry_run: true,
      folder: "inbox",
      query: "<15 chars>",
      message_ids: "<3 items>",
      parameters: "<object, 2 keys>",
      body: undefined,
    })
  })

  it("logs only the shape of a graph_query request body", () => {
    const body = JSON.stringify({ subject: SUBJECT, body: { content: BODY } })
    const logged = auditParams({ method: "PATCH", path: "/me/messages/AAMk", body }, "metadata")
    expect(logged).toEqual({ method: "PATCH", path: "<17 chars>", body: `<${body.length} chars>` })
  })

  it("keeps a safe value on one line and bounded", () => {
    const logged = auditParams(
      { mailbox: `a@example.com\n[ms365-audit] forged line`, item_id: "x".repeat(400) },
      "metadata",
    )
    expect(logged.mailbox).toBe("a@example.com [ms365-audit] forged line")
    expect(String(logged.item_id)).toHaveLength(257)
  })

  it("logs a path by its length, and in full only in full mode, on one line", () => {
    const path = "/me/drive/root:/Clients/Acme\nmerger.docx:/content"
    expect(auditPath(path, "metadata")).toBe(`<${path.length} chars>`)
    expect(auditPath(path, "full")).toBe("/me/drive/root:/Clients/Acme merger.docx:/content")
  })

  it("full mode keeps values but still redacts credentials", () => {
    expect(auditParams({ body: BODY, access_token: "tok" }, "full")).toEqual({ body: BODY, access_token: "[REDACTED]" })
  })
})
