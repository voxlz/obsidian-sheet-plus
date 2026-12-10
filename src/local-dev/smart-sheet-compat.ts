/**
 * Local-development compatibility layer for `@ljcoder/smart-sheet`.
 *
 * The npm build (0.0.3) does not re-export `McpServerManager` or `mcpService`
 * from its root entry, while the monorepo build this source tree expects does.
 * Both are reachable through the package's `./src/*` subpath export, so they are
 * re-exported here alongside everything the root entry already provides.
 */

export * from '@ljcoder/smart-sheet'
export { default as McpServerManager } from '@ljcoder/smart-sheet/src/mcp/McpServerManager'
export { mcpService } from '@ljcoder/smart-sheet/src/mcp/McpService'
