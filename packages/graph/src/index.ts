import {
  authenticateWith,
  type AuthStrategy,
  corsFor,
  createGraphRequest,
  describeHttpAccess,
  loadEnvFileIfPresent,
  MCP_ENDPOINT,
} from "@sapientsai/ms-graph-core"
import { createServer, type SomaServerInstance } from "somamcp/node"
import { z } from "zod"

import { authorizesWithApiKey, presentedApiKey, uploadTargetOf } from "./auth/api-key-gate"
import { createAppOnlyAuthStrategy } from "./auth/app-only-strategy"
import { resolveServerRuntimeConfig, type ServerRuntimeConfig } from "./config"
import { buildAiSearchTool } from "./tools/ai-search"
import { buildDownloadFileTool } from "./tools/download-file"
import { buildMicrosoftGraphBatchTool, buildMicrosoftGraphTool } from "./tools/graph-passthrough"
import { buildReadDocumentTool } from "./tools/read-document"
import { buildSharePointSearchTool } from "./tools/sharepoint-search"
import { buildGetUploadConfigTool } from "./tools/upload-config"
import { buildUploadRoute } from "./upload/upload-route"

loadEnvFileIfPresent()

declare const __VERSION__: string
const VERSION = (typeof __VERSION__ !== "undefined" ? __VERSION__ : "0.0.0-dev") as `${number}.${number}.${number}`

// The Dockerfiles have always set GIT_HASH as a container env, and nothing read it — so a
// running container could name its version but not its build. Two deploys of one tag are
// indistinguishable by version alone, and "which build is actually running" is precisely the
// question asked when a deploy looks wrong. Answering it from the image digest works but costs
// a round trip through the registry.
const gitHash = process.env.GIT_HASH
const BUILD = gitHash !== undefined && gitHash.length > 0 ? ` (${gitHash.slice(0, 7)})` : ""

// The check run on every HTTP call. With MCP_API_KEY, the caller must present it. Without one, every
// call is refused, because this server acts as the app across the whole tenant; the operator can open
// it with HTTP_ALLOW_UNAUTHENTICATED=true. stdio has no caller to check, so it gets none without a key.
//
// Shared by the httpStream transport AND the protected /upload route. Both hand it a web Request.
// presentedApiKey accepts the key from the Authorization header or an ?api_key= query parameter:
// clients that can only be handed a URL have no other way to send it. On the MCP endpoint somamcp
// serves a rejected Response as-is, so a bad or missing key is a 401. Non-async (returns a Promise)
// to satisfy the no-floating-await rule.
type CallerCheck = (request: unknown) => Promise<{ readonly ok: true }>

const isMcpRequest = (request: unknown): boolean =>
  request instanceof Request && new URL(request.url).pathname === MCP_ENDPOINT

const callerCheck = ({ apiKey, openAccess, transport }: ServerRuntimeConfig): CallerCheck | undefined => {
  if (apiKey !== undefined) {
    return (request) =>
      authorizesWithApiKey(presentedApiKey(request), apiKey, uploadTargetOf(request))
        ? Promise.resolve({ ok: true })
        : Promise.reject(new Response("Unauthorized", { status: 401 }))
  }
  if (transport === "stdio") return undefined
  const mcpCheck: CallerCheck =
    openAccess !== undefined
      ? (request) => authenticateWith(openAccess)(request as Request | undefined)
      : () => Promise.reject(new Response("Unauthorized: this server has no MCP_API_KEY set.", { status: 401 }))
  // Without a key only /mcp can ever open. An Error, unlike a Response, leaves the answer to the
  // route, so /upload still says it isn't configured (503).
  return (request) =>
    isMcpRequest(request) ? mcpCheck(request) : Promise.reject(new Error("Unauthorized: no MCP_API_KEY is set."))
}

// App-only Microsoft Graph server on the somamcp shell: auth wired through core's
// AuthStrategy, tools for the generic Graph passthrough, $batch, read_document extraction,
// SharePoint/AI Search, and a protected /upload relay route (POST/PUT). The httpStream
// transport and /upload share one `authenticate` gate via somamcp's `protected` routes.
export const buildServer = (config: ServerRuntimeConfig, auth: AuthStrategy): SomaServerInstance => {
  const authenticate = callerCheck(config)
  const server = createServer({
    name: "microsoft-mcp-server",
    version: VERSION,
    instructions: "Minimal app-only Microsoft Graph MCP server.",
    // read_document on a multi-MB PDF is a long call that produces no output until it finishes,
    // which is exactly what a proxy closes as idle. This writes onto that call's own response
    // stream, and it is the only keepalive that works once httpStream is stateless — the
    // transport-level ping needs a standing server-to-client stream, which stateless has none of.
    // 20s sits comfortably under the shortest idle timeout we are likely to sit behind.
    streamKeepalive: { enabled: true, intervalMs: 20_000 },
    ...(authenticate ? { authenticate } : {}),
  })

  // Reports whether the server can acquire an app-only Microsoft Graph token (no leak).
  server.addTool({
    name: "get_auth_status",
    description: "Report whether the server can acquire an app-only Microsoft Graph token.",
    parameters: z.object({}),
    execute: async () => {
      const result = await auth.getAccessToken()
      return JSON.stringify(
        result.fold(
          (error) => ({ ok: false, mode: "app-only", error: error.message }),
          () => ({ ok: true, mode: "app-only" }),
        ),
      )
    },
  })

  // Generic Graph plumbing from core, driven by the app-only strategy.
  const graph = createGraphRequest(auth)
  server.addTool(buildMicrosoftGraphTool(graph, process.env.MCP_INSTRUCTIONS))
  server.addTool(buildMicrosoftGraphBatchTool(graph))
  server.addTool(buildReadDocumentTool(auth))
  if (config.enableDownloadFile) server.addTool(buildDownloadFileTool(graph))
  server.addTool(buildSharePointSearchTool(graph, config.sharePointSearch))

  // Azure AI Search — optional, only when AZURE_AI_SEARCH_* env is configured.
  if (config.aiSearch) server.addTool(buildAiSearchTool(config.aiSearch))

  // Binary upload relay: a first-class somamcp protected route (POST/PUT /upload) that
  // inherits the shared `authenticate` gate, plus get_upload_config which hands back an
  // opaque ticket (never the raw key) resolving through that same gate.
  server.addTool(buildGetUploadConfigTool(config.publicBaseUrl, config.apiKey))
  server.addRoute(buildUploadRoute(auth, config.apiKey))

  // The Docker HEALTHCHECK probes this, before and without any API key. SomaMCP 2 no longer adds a
  // /ping of its own, so without this route the container went unhealthy and was killed.
  server.addRoute({
    method: "GET",
    path: "/ping",
    handler: () => new Response("pong", { headers: { "content-type": "text/plain" } }),
  })

  return server
}

export const main = async (): Promise<void> => {
  const configResult = resolveServerRuntimeConfig()
  if (configResult.isLeft()) {
    console.error(`[Config] ${configResult.value as string}`)
    process.exit(1)
  }
  const config = configResult.value as ServerRuntimeConfig
  const auth = createAppOnlyAuthStrategy(config.auth)
  const server = buildServer(config, auth)

  if (config.transport === "httpStream") {
    // somamcp 2 serves httpStream stateless only: every request gets a fresh SDK server, and this
    // server has no server->client features that a session would carry. MCP_STATELESS=false used
    // to opt into sessions before somamcp 2; say that it no longer does, rather than ignore it silently.
    if (process.env.MCP_STATELESS?.trim().toLowerCase() === "false") {
      console.error("[Config][WARN] MCP_STATELESS=false is ignored: somamcp 2 serves httpStream stateless only.")
    }
    if (config.publicBaseUrl === undefined) {
      console.error(
        `[Config][WARN] MCP_PUBLIC_BASE_URL is not set and HOST is ${config.host}, so get_upload_config ` +
          "can't build an upload URL callers can reach, and refuses. Set MCP_PUBLIC_BASE_URL to this server's public URL.",
      )
    }
    if (config.openAccess !== undefined) {
      describeHttpAccess(config.openAccess, config.host, "as this app, across the whole tenant", process.env).forEach(
        (line) => console.error(line),
      )
    } else if (config.apiKey === undefined) {
      console.error(
        "[Auth] Warning: MCP_API_KEY is not set, so every call over HTTP is refused. Set it, and have clients send " +
          "Authorization: Bearer <key>.",
      )
    }
    await server.start({
      transportType: "httpStream",
      httpStream: {
        port: config.port,
        host: config.host,
        endpoint: MCP_ENDPOINT,
        ...(config.openAccess !== undefined ? { cors: corsFor(config.openAccess) } : {}),
      },
    })
    console.error(
      `[Server] microsoft-mcp-server v${VERSION}${BUILD} (app-only, stateless) on ${config.host}:${config.port}`,
    )
  } else {
    await server.start({ transportType: "stdio" })
    console.error(`[Server] microsoft-mcp-server v${VERSION}${BUILD} (app-only) on stdio`)
  }
}
