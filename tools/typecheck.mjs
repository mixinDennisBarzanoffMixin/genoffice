// One npm run over every workspace that has a typecheck script. The old root
// script chained `npm run typecheck -w <pkg>` once per package; bun rewrites
// `npm run` to `bun run`, which re-ran the root script with another `-w` each
// time until spawn failed with E2BIG.
import { spawnSync } from 'node:child_process'

const run = spawnSync('npm', ['run', 'typecheck', '--workspaces', '--if-present'], {
  stdio: 'inherit',
})
process.exit(run.status ?? 1)
