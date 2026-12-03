import { defineConfig } from 'vitest/config';

// Vitest uppercases inherited worker env keys on Windows after merging test.env.
// Remove any differently cased shell opt-in before that merge.
if (process.platform === 'win32') delete process.env.TEAMS_MCP_KEYRING;

export default defineConfig({
  test: {
    globals: true,
    environment: 'node',
    env: { TEAMS_MCP_READ_ONLY: 'false', TEAMS_MCP_KEYRING: 'false' },
    include: ['src/**/*.test.ts'],
    coverage: {
      provider: 'v8',
      reporter: ['text', 'html'],
      include: ['src/**/*.ts'],
      exclude: [
        'src/**/*.test.ts',
        'src/research/**',
        'src/index.ts',
      ],
    },
  },
});
