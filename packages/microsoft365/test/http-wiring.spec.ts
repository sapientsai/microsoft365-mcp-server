import { Right } from "functype/either"
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest"

type Config = { readonly auth?: unknown; readonly authenticate?: (request: Request | undefined) => Promise<unknown> }

const { createServer, start } = vi.hoisted(() => {
  const start = vi.fn((_options: unknown) => Promise.resolve())
  const server = { addTool: () => undefined, addRoute: () => undefined, start }
  return { start, createServer: vi.fn((_config: unknown) => server) }
})
vi.mock("somamcp/node", async (original) => ({
  ...(await original<typeof import("somamcp/node")>()),
  createServer,
}))
vi.mock("../src/auth", async (original) => ({
  ...(await original<typeof import("../src/auth")>()),
  initializeAuth: vi.fn(async () => Right(undefined)),
}))
vi.mock("../src/auth/oauth-provider", () => ({ createAzureAuthProvider: () => "PROVIDER" }))

const startWith = async (env: Record<string, string>) => {
  Object.entries(env).forEach(([name, value]) => vi.stubEnv(name, value))
  await import("../src/index")
  await vi.waitFor(() => expect(start).toHaveBeenCalled())
  return {
    config: createServer.mock.calls[0]?.[0] as Config,
    options: start.mock.calls[0]?.[0] as { transportType: string; httpStream?: { cors?: unknown } },
  }
}
const request = (headers: Record<string, string>) =>
  new Request("http://localhost:3000/mcp", { method: "POST", headers })

describe("who may call the server", () => {
  beforeEach(() => {
    vi.resetModules()
    vi.clearAllMocks()
    vi.spyOn(console, "error").mockImplementation(() => undefined)
  })
  afterEach(() => {
    vi.unstubAllEnvs()
    vi.restoreAllMocks()
  })

  it.each(["interactive", "certificate", "client-secret", "client-token"])(
    "requires the token over HTTP in %s mode, and sends no CORS headers",
    async (mode) => {
      const { config, options } = await startWith({
        MS365_AUTH_MODE: mode,
        TRANSPORT_TYPE: "httpStream",
        MCP_HTTP_TOKEN: "secret",
      })
      expect(options.httpStream?.cors).toBe(false)
      await expect(config.authenticate?.(request({}))).rejects.toMatchObject({ status: 401 })
      await expect(config.authenticate?.(request({ authorization: "Bearer secret" }))).resolves.toBeDefined()
    },
  )

  it("leaves oauth-proxy mode to each user's own sign-in", async () => {
    const { config, options } = await startWith({ MS365_AUTH_MODE: "oauth-proxy", MCP_HTTP_TOKEN: "secret" })
    expect(config.auth).toBe("PROVIDER")
    expect(config.authenticate).toBeUndefined()
    expect(options.httpStream?.cors).toBe(true)
  })

  it("adds no check on stdio", async () => {
    const { config, options } = await startWith({ MS365_AUTH_MODE: "client-token", TRANSPORT_TYPE: "stdio" })
    expect(options.transportType).toBe("stdio")
    expect(config.authenticate).toBeUndefined()
  })
})
