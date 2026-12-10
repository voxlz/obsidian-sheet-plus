import { mcpService as upstreamMcpService } from '@ljcoder/smart-sheet/src/mcp/McpService'

/**
 * Local-development compatibility layer for `@ljcoder/smart-sheet`.
 *
 * The npm build (0.0.3) is older than this source tree:
 *  - it does not re-export `McpServerManager` / `mcpService` from its root entry,
 *  - and its `mcpService` lacks `setUniverApi`, which the sheet view calls on mount.
 *
 * Both are reachable through the package's `./src/*` subpath export, so the root
 * entry is re-exported here and the missing method is supplied when absent.
 */

export * from '@ljcoder/smart-sheet'
export { default as McpServerManager } from '@ljcoder/smart-sheet/src/mcp/McpServerManager'

type McpServiceRecord = Record<string, unknown>

const base = upstreamMcpService as unknown as McpServiceRecord

export const mcpService: typeof upstreamMcpService = new Proxy(upstreamMcpService, {
  get(target, property, receiver) {
    if (property === 'setUniverApi' && typeof (target as unknown as McpServiceRecord).setUniverApi !== 'function') {
      // The npm build has no Univer binding; keep the reference for parity and
      // let the rest of the service keep working.
      return (api: unknown) => {
        base.univerApi = api
      }
    }

    return Reflect.get(target, property, receiver)
  },
})
