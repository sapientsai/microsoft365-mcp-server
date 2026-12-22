import type { DirectLogger } from "functype-log"
import { createDirectConsoleLogger } from "functype-log"

const logger: DirectLogger = createDirectConsoleLogger({ prefix: "[ms365-audit]" })

/**
 * How much of a tool call's parameters the audit log records.
 *
 * - `metadata` (default): the value of a key on the safe list, and only the shape of everything else
 *   (`<42 chars>`, `<3 items>`). Mail bodies, subjects, recipients, file content, search terms and
 *   Graph request bodies never reach the log.
 * - `full`: every value, credentials still redacted. For local debugging only; container logs that
 *   ship to a hosted service would copy every drafted message there.
 */
export type AuditParamsMode = "metadata" | "full"

export const auditParamsMode = (env: NodeJS.ProcessEnv = process.env): AuditParamsMode =>
  env.MS365_AUDIT_LOG_PARAMS?.trim().toLowerCase() === "full" ? "full" : "metadata"

// Keys whose value an audit trail needs and that rarely carry content: choice keys (some are plain
// strings in their schemas, so free text is possible and gets capped by oneLine), the folder, and
// the target mailbox. A key not listed here is logged by shape only, so a new tool's content field
// stays out of the log without anyone remembering it. The README's "Audit log" section lists these.
const SAFE_KEYS: ReadonlySet<string> = new Set([
  "action",
  "api_version",
  "first_day_of_week",
  "folder",
  "format",
  "importance",
  "mailbox",
  "mark_importance",
  "method",
  "pattern",
  "position",
  "range_type",
  "response",
  "status",
  "top",
  "version",
])

const REDACTED_KEYS: ReadonlySet<string> = new Set(["access_token", "password", "secret", "content_type"])

const MAX_SAFE_VALUE_CHARS = 256

const isSafeKey = (key: string): boolean => SAFE_KEYS.has(key) || key.endsWith("_id")

// eslint-disable-next-line no-control-regex -- stripping control characters is the point
const CONTROL_CHARS = /[\u0000-\u001f\u007f]+/g

// A safe value is still caller-supplied: keep it on one line and bounded.
const oneLine = (value: string): string => {
  const flat = value.replace(CONTROL_CHARS, " ")
  return flat.length > MAX_SAFE_VALUE_CHARS ? `${flat.slice(0, MAX_SAFE_VALUE_CHARS)}…` : flat
}

const shapeOf = (value: unknown): unknown => {
  if (value === null || value === undefined) return value
  if (typeof value === "boolean" || typeof value === "number") return value
  if (typeof value === "string") return `<${value.length} chars>`
  if (Array.isArray(value)) return `<${value.length} items>`
  if (typeof value === "object") return `<object, ${Object.keys(value).length} keys>`
  return `<${typeof value}>`
}

const metadataValue = (key: string, value: unknown): unknown =>
  isSafeKey(key) && typeof value === "string" ? oneLine(value) : shapeOf(value)

export const auditParams = (params: Record<string, unknown>, mode: AuditParamsMode): Record<string, unknown> =>
  Object.fromEntries(
    Object.entries(params).map(([k, v]) => [
      k,
      REDACTED_KEYS.has(k) ? "[REDACTED]" : mode === "full" ? v : metadataValue(k, v),
    ]),
  )

/** A file path for a log line outside the audit log: its length, or the path itself in `full` mode. */
export const auditPath = (path: string, mode: AuditParamsMode = auditParamsMode()): string =>
  mode === "full" ? oneLine(path) : `<${path.length} chars>`

export const auditToolCall = (toolName: string, params: Record<string, unknown>): void => {
  logger.info(`tool:${toolName}`, { tool: toolName, params: auditParams(params, auditParamsMode()) })
}

export const auditToolResult = (toolName: string, success: boolean, durationMs: number): void => {
  const log = success ? logger.info : logger.warn
  log(`result:${toolName}`, { tool: toolName, success, durationMs })
}

export const auditToolError = (toolName: string, error: string): void => {
  logger.error(`error:${toolName}`, { tool: toolName, error })
}

export const auditAuth = (event: string, metadata?: Record<string, unknown>): void => {
  logger.info(`auth:${event}`, metadata)
}
