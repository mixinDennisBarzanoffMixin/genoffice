// One npm run over every workspace with a typecheck script. Do not chain
// `npm run typecheck -w <pkg>` in package.json: bun rewrites `npm run` to
// `bun run`, which re-runs the root script with one more `-w` each time until
// spawn fails with E2BIG.
import { spawnSync } from 'node:child_process'

const run = spawnSync('npm', ['run', 'typecheck', '--workspaces', '--if-present'], {
  stdio: 'inherit',
})
process.exit(run.status ?? 1)
