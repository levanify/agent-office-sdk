import { execFile, spawnSync } from 'node:child_process'
import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { expect, it } from 'vitest'
import { version } from '../../../../packaging/image-tag.mjs'

it('V01 exports and restores only the selected local server and tool images [cap:WORK-H4]', async () => {
  const root = fileURLToPath(new URL('../../../../', import.meta.url))
  const cwd = await mkdtemp(join(tmpdir(), 'office-bundle-'))
  const run = promisify(execFile)
  try {
    await cp(join(root, 'packaging'), join(cwd, 'packaging'), {
      recursive: true,
      filter: (path) => !path.endsWith('/dist'),
    })
    await mkdir(join(cwd, 'docs/guide'), { recursive: true })
    await mkdir(join(cwd, 'packaging/dist'))
    await writeFile(join(cwd, 'LICENSE'), 'license')
    await writeFile(join(cwd, 'packaging/dist/THIRD-PARTY-LICENCES.txt'), 'notices')
    const dist = join(cwd, 'packaging/dist'),
      first = join(dist, `office-${version}-arm64.tar.gz`)
    await writeFile(first, 'existing')
    await writeFile(
      join(cwd, 'docker'),
      [
        '#!/bin/sh',
        'set -eu',
        'echo "$@" >> calls',
        'case "$1" in',
        'image) echo arm64 ;;',
        'save) echo "$4 $5 $6" > "$3" ;;',
        'run) echo canvas-linux ;;',
        '*) exit 1 ;;',
        'esac',
      ].join('\n'),
      { mode: 0o700 },
    )
    const bundle = (tag: string) =>
      run(process.execPath, ['--no-env-file', '--no-install', 'packaging/bundle.mjs', '--tag', tag], {
        cwd,
        env: { PATH: cwd + ':/usr/bin:/bin', HOME: cwd },
        timeout: 10_000,
      })
    await bundle('trial-01')
    const calls = await readFile(join(cwd, 'calls'), 'utf8')
    expect(
      calls.split('\n').find((line) => line.startsWith('image inspect') && line.includes('office-server:')),
    ).toContain('office-server:trial-01')
    expect(calls).not.toContain(version)
    expect(await readFile(first, 'utf8')).toBe('existing')
    const name = 'office-trial-01-arm64'
    await run('tar', ['-xzf', join(dist, name + '.tar.gz')], { cwd })
    const compose = await readFile(join(cwd, name, 'compose.yaml'), 'utf8')
    expect(compose.match(/image: [^\n]+/g)).toEqual([
      'image: office-server:trial-01',
      'image: postgres:16',
      'image: office-server:trial-01',
      'image: office-tools:trial-01',
    ])
    expect(await readFile(join(cwd, name, 'images.tar'), 'utf8')).toBe(
      'office-server:trial-01 office-tools:trial-01 postgres:16\n',
    )
    const invalid = spawnSync(
      process.execPath,
      ['--no-env-file', '--no-install', 'packaging/bundle.mjs', '--tag', '../elsewhere'],
      {
        cwd,
        encoding: 'utf8',
        env: { PATH: cwd + ':/usr/bin:/bin', HOME: cwd },
        timeout: 10_000,
      },
    )
    expect(invalid.status).toBe(1)
    expect(invalid.stderr).toContain('Choose a valid local image tag')
    expect(await readFile(join(cwd, 'calls'), 'utf8')).toBe(calls)
  } finally {
    await rm(cwd, { recursive: true, force: true })
  }
})
