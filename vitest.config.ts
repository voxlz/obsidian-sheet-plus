import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const obsidianStub = fileURLToPath(new URL('./tests/stubs/obsidian.ts', import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      // `obsidian` is types-only at runtime; tests use a stub instead.
      obsidian: obsidianStub,
    },
  },
})
