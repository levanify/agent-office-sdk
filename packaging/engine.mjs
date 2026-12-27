import { execFile } from 'node:child_process'
import { copyFile, mkdir } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const run = promisify(execFile)
export async function buildEngine(root) {
  const crate = join(root, 'packages/sheet/engine'),
    target = 'wasm32-unknown-unknown',
    to = join(root, 'packages/server/engine/sheet_engine.wasm'),
    { CARGO_TARGET_DIR: _, ...env } = process.env
  await run('cargo', ['build', '--release', '--locked', '--target', target], {
    cwd: crate,
    maxBuffer: 1e8,
    env: { ...env, RUSTFLAGS: '-D warnings' },
  }).catch((error) => {
    throw new Error(
      `The calculation engine could not be built. It needs Rust from https://rustup.rs, which reads the version from ${join(crate, 'rust-toolchain.toml')}:\n${error.stderr ?? error.message}`,
      { cause: error },
    )
  })
  await mkdir(dirname(to), { recursive: true })
  await copyFile(join(crate, 'target', target, 'release/sheet_engine.wasm'), to)
  return to
}

if (process.argv[1] === fileURLToPath(import.meta.url))
  process.stdout.write(`${await buildEngine(fileURLToPath(new URL('..', import.meta.url)))}\n`)
