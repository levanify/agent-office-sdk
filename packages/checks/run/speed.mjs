import { spawnSync } from 'node:child_process'
import { cpus, loadavg } from 'node:os'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url)),
  [load = 0] = loadavg()
if (load > cpus().length / 2) {
  console.log(
    `speed: not decided. The computer is busy (load ${load.toFixed(1)} on ${cpus().length} cores). Run it again when it is quiet`,
  )
  process.exitCode = 2
} else {
  const command =
    process.argv.length === 2
      ? ['packages/checks/factory/speed.ts']
      : ['packages/checks/factory/runtime/tests.ts', '--speed', ...process.argv.slice(2)]
  process.exitCode =
    spawnSync(process.execPath, ['--no-env-file', '--no-install', ...command], {
      cwd: root,
      stdio: 'inherit',
      env: { ...process.env, SPEED: 'yes' },
    }).status ?? 1
}
