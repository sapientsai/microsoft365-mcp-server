import { type AuthStrategy } from "@sapientsai/ms-graph-core"
import { Right } from "functype/either"
import { describe, expect, it } from "vitest"

import { resolveServerRuntimeConfig, type ServerRuntimeConfig } from "../src/config"
import { buildServer } from "../src/index"

const auth: AuthStrategy = { getAccessToken: () => Promise.resolve(Right("TOKEN")) }
const credentials = { MS_GRAPH_TENANT_ID: "tenant", MS_GRAPH_CLIENT_ID: "client", MS_GRAPH_CLIENT_SECRET: "secret" }
const configFrom = (env: NodeJS.ProcessEnv) =>
  resolveServerRuntimeConfig({ ...credentials, ...env }).value as ServerRuntimeConfig

const call = async (env: NodeJS.ProcessEnv, headers: Record<string, string> = {}, path = "/mcp") => {
  const response = await buildServer(configFrom(env), auth).fetch(
    new Request(`http://localhost:8080${path}`, {
      method: "POST",
      headers: {
        host: "localhost:8080",
        accept: "application/json, text/event-stream",
        "content-type": "application/json",
        "mcp-protocol-version": "2025-06-18",
        ...headers,
      },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list", params: {} }),
    }),
  )
  return { status: response.status, body: await response.text() }
}

describe("who may call the app-only server over HTTP", () => {
  it.each([
    ["no key", {}],
    ["a blank key", { MCP_API_KEY: " " }],
    ["a mistyped opt-out", { HTTP_ALLOW_UNAUTHENTICATED: "1" }],
  ])("refuses every call with %s, and says what to set", async (_label, env: NodeJS.ProcessEnv) => {
    const bare = await call(env)
    expect(bare.status).toBe(401)
    expect(bare.body).toContain("MCP_API_KEY")
    expect((await call(env, { authorization: "Bearer anything" })).status).toBe(401)
    expect((await call(env, { authorization: "Bearer undefined" })).status).toBe(401)
    expect((await call(env, {}, "/upload?path=/me/drive/root:/a.txt:/content")).status).toBe(503)
  })

  it("lists tools with the key, and only with it", async () => {
    const env = { MCP_API_KEY: "made-up-key" }
    expect((await call(env)).status).toBe(401)
    const listed = await call(env, { authorization: "Bearer made-up-key" })
    expect(listed.status).toBe(200)
    expect(listed.body).toContain("microsoft_graph")
  })

  it("keeps checking the key when HTTP_ALLOW_UNAUTHENTICATED is set beside it", async () => {
    expect((await call({ MCP_API_KEY: "made-up-key", HTTP_ALLOW_UNAUTHENTICATED: "true" })).status).toBe(401)
  })

  it("stays closed when MCP_HTTP_TOKEN, which this server doesn't use, is set beside the opt-out", async () => {
    const env = { HTTP_ALLOW_UNAUTHENTICATED: "true", MCP_HTTP_TOKEN: "made-up-token" }
    expect((await call(env)).status).toBe(401)
    expect((await call(env, { authorization: "Bearer made-up-token" })).status).toBe(401)
  })

  it("opens only /mcp, to local callers, with HTTP_ALLOW_UNAUTHENTICATED=true", async () => {
    const env = { HTTP_ALLOW_UNAUTHENTICATED: "true" }
    expect((await call(env)).status).toBe(200)
    expect((await call(env, { host: "attacker.example" })).status).toBe(403)
    expect((await call(env, { origin: "https://attacker.example" })).status).toBe(403)
    expect((await call(env, {}, "/upload?path=/me/drive/root:/a.txt:/content")).status).toBe(503)
  })

  it.each(["/%6dcp", "/mcp/", "/health/detail", "/%68ealth/detail", "/info", "/dashboard"])(
    "keeps %s closed with HTTP_ALLOW_UNAUTHENTICATED=true",
    async (path) => {
      expect([401, 404, 405]).toContain((await call({ HTTP_ALLOW_UNAUTHENTICATED: "true" }, {}, path)).status)
    },
  )

  it("adds no check on stdio", () => {
    expect(configFrom({ TRANSPORT_TYPE: "stdio" }).transport).toBe("stdio")
    expect(() => buildServer(configFrom({ TRANSPORT_TYPE: "stdio" }), auth)).not.toThrow()
  })
})
