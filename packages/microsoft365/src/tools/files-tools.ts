import { readFile, stat } from "node:fs/promises"
import { basename } from "node:path"

import {
  contentTypeProblem,
  describeFetchError,
  drivePath,
  filenameFromPath,
  formatBytes,
  graphPath,
  ifMatchConflictProblem,
  ifMatchProblem,
  isTextMimeType,
  isUnknownMimeType,
  looksLikeText,
  MAX_UPLOAD_SIZE,
  mintUploadTicket,
  resolveUploadContentType,
  SIMPLE_UPLOAD_LIMIT,
  uploadDriveContent,
  type UploadTarget,
} from "@sapientsai/ms-graph-core"
import type { Either } from "functype/either"
import { Left, Right } from "functype/either"
import { UserError } from "somamcp"

import { getAccessToken } from "../auth"
import { GRAPH_API_BASE } from "../auth/scopes"
import { getContextToken } from "../auth/token-context"
import { tokenScopes } from "../auth/token-facts"
import { getGraphClient } from "../client/graph-client"
import { defaultVersion } from "../client/graph-version"
import type { GraphApiError, GraphDriveItem, ODataResponse } from "../types"
import { auditPath } from "../utils/audit"
import { formatDriveItemDetail, formatDriveItemList } from "../utils/formatters"

const requireClient = () => {
  const client = getGraphClient()
  if (client.isNone()) return null
  return client.orThrow()
}

const isENOENT = (error: unknown): boolean =>
  typeof error === "object" && error !== null && "code" in error && (error as { code: unknown }).code === "ENOENT"

const MAX_INLINE_SIZE = 100 * 1024 // 100KB

// OneDrive answers a token with no Files permission with 404 "Item not found" rather than 403, which
// reads as a missing folder or an empty drive. When the token's own scopes show that is the cause, say
// so. Only a not-found or forbidden answer can mean that, so throttling, network and auth failures keep
// their own message, and the scopes are not read for them. Sites.* also grants OneDrive access, and a
// token whose scopes cannot be read gets no hint, since the cause is then unknown.
const DRIVE_SCOPE_PREFIXES = ["Files.", "Sites."]

const driveError = async (action: string, error: GraphApiError): Promise<UserError> => {
  const plain = new UserError(`Failed to ${action}: ${error.message}`)
  if (error.type !== "not_found" && error.type !== "forbidden") return plain

  const scopes = await tokenScopes()
  const lacksDriveScope =
    scopes.length > 0 && !scopes.some((scope) => DRIVE_SCOPE_PREFIXES.some((prefix) => scope.startsWith(prefix)))
  if (!lacksDriveScope) return plain
  return new UserError(
    `Failed to ${action}: ${error.message}. The signed-in token has no Files permission, so OneDrive ` +
      `cannot be read — add Files.Read or Files.ReadWrite to the app registration and grant consent.`,
  )
}

export const listDriveItems = async (params: {
  folder_id?: string
  folder_path?: string
  fetch_all_pages?: boolean
}): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  if (params.folder_path) {
    const path = params.folder_path.replace(/^\/+/, "")
    if (params.fetch_all_pages) {
      const result = await client.requestPaginated<GraphDriveItem>(
        graphPath`/me/drive/root:/${drivePath(path)}:/children`,
      )
      if (result.isLeft()) return Left(await driveError("list drive items", result.value as GraphApiError))
      return Right(result.map((items) => formatDriveItemList(items)).orThrow())
    }
    const result = await client.listDriveItemsByPath(path)
    if (result.isLeft()) return Left(await driveError("list drive items", result.value as GraphApiError))
    return Right(result.map((response) => formatDriveItemList((response as ODataResponse<never>).value)).orThrow())
  }

  if (params.fetch_all_pages) {
    const path = params.folder_id ? graphPath`/me/drive/items/${params.folder_id}/children` : "/me/drive/root/children"
    const result = await client.requestPaginated<GraphDriveItem>(path)
    if (result.isLeft()) return Left(await driveError("list drive items", result.value as GraphApiError))
    return Right(result.map((items) => formatDriveItemList(items)).orThrow())
  }

  const result = await client.listDriveItems(params.folder_id)
  if (result.isLeft()) return Left(await driveError("list drive items", result.value as GraphApiError))
  return Right(result.map((response) => formatDriveItemList((response as ODataResponse<never>).value)).orThrow())
}

export const getDriveItem = async (params: { item_id: string }): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  const result = await client.getDriveItem(params.item_id)
  return result
    .mapLeft((error) => new UserError(`Failed to get drive item: ${error.message}`))
    .map(formatDriveItemDetail)
}

export const SEARCH_DEFAULT_TOP = 25

export const searchFiles = async (params: {
  query: string
  top?: number
  fetch_all_pages?: boolean
}): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  if (params.fetch_all_pages) {
    const result = await client.searchAllFiles(params.query)
    if (result.isLeft()) return Left(await driveError("search files", result.value as GraphApiError))
    return Right(
      result
        .map((items) => formatDriveItemList(items as ReadonlyArray<GraphDriveItem>, { fromSearch: true }))
        .orThrow(),
    )
  }

  const result = await client.searchFiles(params.query, { $top: params.top ?? SEARCH_DEFAULT_TOP })
  if (result.isLeft()) return Left(await driveError("search files", result.value as GraphApiError))
  return Right(
    result
      .map((response) => formatDriveItemList((response as ODataResponse<GraphDriveItem>).value, { fromSearch: true }))
      .orThrow(),
  )
}

export const downloadFile = async (params: {
  item_id: string
  drive_id?: string
}): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  const metaResult = await client.downloadFile(params.item_id, params.drive_id)
  if (metaResult.isLeft()) {
    return Left(new UserError(`Failed to get file info: ${(metaResult.value as { message: string }).message}`))
  }

  const item = metaResult.value as GraphDriveItem
  // The one tool that hands over the download URL: fetching the file is what it was asked for.
  const detail = formatDriveItemDetail(item, { includeDownloadUrl: true })

  if (!item.file) return Right(detail) // a folder: no content to show

  const { mimeType } = item.file
  // An unknown type (OneDrive's octet-stream for any extension it does not recognise) could be a
  // .log or a zip; only the bytes can say, so those are fetched and sniffed too.
  const mayBeText = isTextMimeType(mimeType) || isUnknownMimeType(mimeType)
  if (!mayBeText || (item.size ?? 0) > MAX_INLINE_SIZE) return Right(detail)

  const contentResult = await client.downloadFileContent(params.item_id, params.drive_id)
  if (contentResult.isLeft()) return Right(detail)

  const bytes = contentResult.value as Uint8Array
  if (!isTextMimeType(mimeType) && !looksLikeText(bytes, item.name)) return Right(detail)

  const content = new TextDecoder("utf-8").decode(bytes)
  return Right(`${detail}\n\n## Content\n\n\`\`\`\n${content}\n\`\`\``)
}

export const createFolder = async (params: { parent_id: string; name: string }): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  const result = await client.createFolder(params.parent_id, params.name)
  return result
    .mapLeft((error) => new UserError(`Failed to create folder: ${error.message}`))
    .map((item) => `Folder created.\n\n${formatDriveItemDetail(item)}`)
}

const UPLOAD_FILE_MAX_BYTES = 4 * 1024 * 1024 // 4 MB — Graph simple-PUT ceiling

const BINARY_REDIRECT_MESSAGE =
  "Binary uploads are not supported via upload_file. Use get_upload_config (HTTP deployments) or upload_file_from_path (stdio/local) instead — both stream binary directly to Graph without round-tripping bytes through the LLM."

export const uploadFile = async (params: {
  path: string
  content: string
  content_type?: string
  conflict_behavior?: "rename" | "replace" | "fail"
  if_match?: string
}): Promise<Either<UserError, string>> => {
  const client = requireClient()
  if (!client) return Left(new UserError("MS 365 client not initialized. Check authentication."))

  // A blank content_type means the default, as if it were left out.
  const explicitContentType = params.content_type?.trim() === "" ? undefined : params.content_type
  const problem =
    ifMatchConflictProblem(params.conflict_behavior, params.if_match) ??
    ifMatchProblem(params.if_match) ??
    contentTypeProblem(explicitContentType)
  if (problem) return Left(new UserError(problem))

  const contentType = explicitContentType ?? "text/plain"
  if (!isTextMimeType(contentType)) {
    return Left(new UserError(BINARY_REDIRECT_MESSAGE))
  }

  const size = Buffer.byteLength(params.content, "utf8")
  if (size > UPLOAD_FILE_MAX_BYTES) {
    return Left(
      new UserError(
        `Text content is ${size} bytes (> 4 MB simple-PUT limit). Use get_upload_config (HTTP) or upload_file_from_path (stdio) for larger files.`,
      ),
    )
  }

  const result = await client.uploadFile(
    params.path,
    params.content,
    contentType,
    params.conflict_behavior ?? (params.if_match !== undefined ? "replace" : "rename"),
    params.if_match,
  )
  return result
    .mapLeft((error) => new UserError(`Failed to upload file: ${error.message}`))
    .map((item) => `File uploaded.\n\n${formatDriveItemDetail(item)}`)
}

// Resolve the real Graph token server-side and hand back an opaque, short-lived
// ticket instead — the raw delegated JWT must never land in the tool transcript.
// Nor does the shared MS365_UPLOAD_TOKEN: it never expires. When no Graph token resolves there is
// no header, because the relay could not upload with that secret either: it needs the same token.
export const relayAuthHeader = async (target: UploadTarget): Promise<string | undefined> => {
  const graphToken =
    getContextToken() ??
    (await getAccessToken()).fold<string | undefined>(
      () => undefined,
      (value) => value as string,
    )
  return graphToken ? `Authorization: Bearer ${mintUploadTicket(graphToken, target)}` : undefined
}

// Both upload config tools need a ticket: a curl without one can only be refused by the relay.
export const NO_UPLOAD_TICKET_MESSAGE =
  "No Microsoft Graph token is available to mint an upload ticket, so the relay would refuse the upload. " +
  "Sign in (or call set_access_token in client-token mode), then call this tool again."

export const relayCurl = (localFile: string, relayUrl: string, authHeader: string | undefined): string =>
  [
    `base64 "${localFile}" | tr -d '\\n'`,
    "| curl -X POST",
    authHeader ? `-H "${authHeader}"` : undefined,
    `-H "Content-Type: text/plain"`,
    `--data-binary @-`,
    `"${relayUrl}"`,
  ]
    .filter(Boolean)
    .join(" \\\n  ")

export const getUploadConfig = async (params: {
  path: string
  localFile?: string
  contentType?: string
  conflictBehavior?: "rename" | "replace" | "fail"
  ifMatch?: string
}): Promise<Either<UserError, string>> => {
  await Promise.resolve()
  if (!/:\/content$/i.test(params.path)) {
    return Left(new UserError('path must end with ":/content" (e.g., /me/drive/root:/Documents/file.docx:/content)'))
  }
  // As on the relay, a blank contentType means "work it out from the file name".
  const rawContentType = params.contentType?.trim()
  const explicitContentType = rawContentType === "" ? undefined : rawContentType
  // The relay reads a blank ifMatch as no condition, so a blank one here must not reach its URL.
  const problem =
    ifMatchConflictProblem(params.conflictBehavior, params.ifMatch) ??
    ifMatchProblem(params.ifMatch, "ifMatch") ??
    contentTypeProblem(explicitContentType, "contentType")
  if (problem) return Left(new UserError(problem))

  const baseUrl = resolveUploadBaseUrl()
  if (!baseUrl) {
    return Left(
      new UserError(
        "Upload endpoint base URL not configured. Set MS365_PUBLIC_BASE_URL (or MS365_OAUTH_BASE_URL in oauth-proxy mode), or run with TRANSPORT_TYPE=httpStream.",
      ),
    )
  }

  const filename = filenameFromPath(params.path)
  const contentType = resolveUploadContentType(explicitContentType, filename)
  const conflictBehavior = params.conflictBehavior ?? (params.ifMatch !== undefined ? "replace" : "rename")
  const localFile = params.localFile ?? "{local_file_path}"

  const query = new URLSearchParams({
    path: params.path,
    conflictBehavior,
    contentType,
    encoding: "base64",
    ...(params.ifMatch !== undefined ? { ifMatch: params.ifMatch } : {}),
  })
  const uploadUrl = `${baseUrl}/upload?${query.toString()}`
  const authHeader = await relayAuthHeader({ relay: "drive", path: params.path })
  if (authHeader === undefined) return Left(new UserError(NO_UPLOAD_TICKET_MESSAGE))
  const reachability = await probeGraphReachability()
  const curlParts = relayCurl(localFile, uploadUrl, authHeader)

  const payload = {
    uploadUrl,
    method: "POST",
    contentType,
    conflictBehavior,
    ...(params.ifMatch !== undefined ? { ifMatch: params.ifMatch } : {}),
    maxSize: "250 MB",
    encoding: "base64",
    authHeader,
    curl: curlParts,
    graphReachableFromServer: reachability.ok,
    graphReachabilityDetail: reachability.detail,
    notes: [
      "Pipe base64-encoded file bytes to uploadUrl via POST with --data-binary @-.",
      "Server decodes base64, then PUTs to Microsoft Graph (simple PUT up to 4 MB; chunked session upload above).",
      "Intermediate folders in the Graph path are auto-created.",
      ...(params.ifMatch !== undefined
        ? [
            "The upload is conditional: it replaces the file only if its eTag still matches. If it changed, the relay answers 412 precondition-failed; read the file again, re-apply the change, and get a new upload config with the new eTag.",
          ]
        : []),
      "The Authorization value is an opaque upload ticket, not your Graph token. It is good once, for this upload's path only, within about 10 minutes. After a failed or interrupted curl, call get_upload_config again for a new one.",
      "If a /upload call fails with a network error, check graphReachableFromServer: it reflects whether THIS server can reach Microsoft Graph. false ⇒ a server-side egress/DNS/TLS problem, not your client; true ⇒ report the returned error text (it includes the underlying cause). Before uploading again, check whether the file arrived: the upload may have gone through.",
    ],
  }

  return Right(JSON.stringify(payload, null, 2))
}

export const uploadFileFromPath = async (params: {
  local_path: string
  path: string
  content_type?: string
  conflict_behavior?: "rename" | "replace" | "fail"
  if_match?: string
}): Promise<Either<UserError, string>> => {
  if (!/:\/content$/i.test(params.path)) {
    return Left(new UserError('path must end with ":/content" (e.g., /me/drive/root:/Documents/file.docx:/content)'))
  }
  // A blank content_type means "work it out from the file name", as if it were left out.
  const explicitContentType = params.content_type?.trim() === "" ? undefined : params.content_type
  const problem =
    ifMatchConflictProblem(params.conflict_behavior, params.if_match) ??
    ifMatchProblem(params.if_match) ??
    contentTypeProblem(explicitContentType)
  if (problem) return Left(new UserError(problem))

  const fileNotFoundMessage = `File not found: ${params.local_path}. If this file was generated in a cloud environment (e.g., claude.ai), use Desktop Commander's write_file to save it to the local filesystem first, then retry.`

  const stats = await stat(params.local_path).catch((error: unknown) => error as Error)
  if (stats instanceof Error) {
    if (isENOENT(stats)) return Left(new UserError(fileNotFoundMessage))
    return Left(new UserError(`Cannot read local file: ${stats.message}`))
  }
  if (!stats.isFile()) {
    return Left(new UserError(`local_path is not a regular file: ${params.local_path}`))
  }
  if (stats.size > MAX_UPLOAD_SIZE) {
    return Left(new UserError(`File too large (${formatBytes(stats.size)}, max ${formatBytes(MAX_UPLOAD_SIZE)})`))
  }

  const buffer = await readFile(params.local_path).catch((error: unknown) => error as Error)
  if (buffer instanceof Error) {
    if (isENOENT(buffer)) return Left(new UserError(fileNotFoundMessage))
    return Left(new UserError(`Failed to read local file: ${buffer.message}`))
  }

  const sessionToken = getContextToken()
  const resolvedToken =
    sessionToken ??
    (await (async () => {
      const result = await getAccessToken()
      return result.fold<string | undefined>(
        () => undefined,
        (value) => value as string,
      )
    })())
  if (!resolvedToken) {
    return Left(new UserError("No access token available. Check authentication mode."))
  }

  const filename = filenameFromPath(params.path) ?? basename(params.local_path)
  const contentType = resolveUploadContentType(explicitContentType, filename)
  const conflictBehavior = params.conflict_behavior ?? "rename"
  const apiBase = `${GRAPH_API_BASE}/${defaultVersion()}`
  const conditional = params.if_match !== undefined

  console.error(
    `[Upload] local=${auditPath(params.local_path)} bytes=${buffer.length} contentType=${contentType} mode=${!conditional && buffer.length <= SIMPLE_UPLOAD_LIMIT ? "simple" : "session"}${conditional ? " if-match" : ""}`,
  )

  const result = await uploadDriveContent(apiBase, params.path, resolvedToken, buffer, contentType, conflictBehavior, {
    ifMatch: params.if_match,
  })

  return result
    .mapLeft((error) => new UserError(`Failed to upload file: ${error.message}`))
    .map((item) => `File uploaded (${formatBytes(buffer.length)}).\n\n${formatDriveItemDetail(item)}`)
}

// Server-side reachability probe: an unauthenticated GET to Graph returns 401 quickly
// when egress works (any HTTP response proves reachability); a thrown fetch means the
// server itself cannot reach Graph (DNS/TLS/egress). This replaces the previous, false
// claim that upload failures were a client-side sandbox bug.
const probeGraphReachability = async (): Promise<{ ok: boolean; detail: string }> => {
  try {
    const response = await fetch(`${GRAPH_API_BASE}/v1.0/`, {
      method: "GET",
      signal: AbortSignal.timeout(5000),
    })
    return { ok: true, detail: `reached Graph (HTTP ${response.status})` }
  } catch (error) {
    return { ok: false, detail: describeFetchError(error).message }
  }
}

export const resolveUploadBaseUrl = (): string | undefined => {
  const explicit = process.env.MS365_PUBLIC_BASE_URL ?? process.env.MS365_OAUTH_BASE_URL
  if (explicit) return explicit.replace(/\/$/, "")

  if (process.env.TRANSPORT_TYPE === "httpStream" || process.env.MS365_AUTH_MODE === "oauth-proxy") {
    const port = process.env.PORT ?? "3000"
    const host = process.env.HOST ?? "127.0.0.1"
    return `http://${host}:${port}`
  }

  return undefined
}
