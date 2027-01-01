import { cp, mkdir, mkdtemp, readFile, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { isDeepStrictEqual } from 'node:util'
import { extract } from 'tar'

function record(value: unknown): value is Readonly<Record<string, unknown>> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

async function cardIn(archive: string, stage: string): Promise<string> {
  const folder = await mkdtemp(join(stage, 'card-'))
  try {
    await extract({ file: archive, cwd: folder }, ['package/package.json'])
    return await readFile(join(folder, 'package/package.json'), 'utf8')
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}

export async function serverArchives(out: string, stage: string, version: string) {
  await mkdir(join(stage, 'archives'))
  const pending = new Set(['server'])
  const dependencies: Record<string, string> = {}
  const overrides: Record<string, string> = {}
  for (const name of pending) {
    const id = '@office/' + name
    const file = 'office-' + name + '-' + version + '.tgz'
    const copy = join(stage, 'archives', file)
    await cp(join(out, 'archives', file), copy)
    const manifest: unknown = JSON.parse(await readFile(join(out, 'packages', name, 'package.json'), 'utf8'))
    const packed = await cardIn(copy, stage)
    if (
      !record(manifest) ||
      manifest['name'] !== id ||
      manifest['version'] !== version ||
      !record(manifest['dependencies']) ||
      !isDeepStrictEqual(manifest, JSON.parse(packed))
    )
      throw new Error('Expected ' + id + '@' + version + ' in ' + file)
    const target = name === 'server' ? dependencies : overrides
    target[id] = 'file:archives/' + file
    for (const [dependency, pin] of Object.entries(manifest['dependencies'])) {
      if (typeof pin !== 'string' || pin.length === 0) throw new Error('Invalid dependency in ' + id)
      if (name === 'server' && dependency === 'effect') dependencies[dependency] = pin
      if (/^@agent-(?:access|kit)\//.test(dependency)) {
        const vendored = 'archives/' + dependency.slice(1).replace('/', '-') + '-' + pin + '.tgz'
        await cp(join(out, vendored), join(stage, vendored))
        dependencies[dependency] = overrides[dependency] = 'file:' + vendored
      }
      if (!dependency.startsWith('@office/')) continue
      if (!/^@office\/[a-z][a-z0-9-]*$/.test(dependency) || pin !== version)
        throw new Error('Expected ' + dependency + '@' + version + ' in ' + id)
      pending.add(dependency.slice('@office/'.length))
    }
  }
  return { dependencies, overrides }
}
