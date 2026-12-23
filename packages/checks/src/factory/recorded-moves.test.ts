import { mkdir, mkdtemp, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { afterEach, beforeEach, expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { filesAgainst } from '../../factory/expanded/verify.ts'

const old = 'packages/sheet/src/layout/mixing.ts',
  now = 'packages/sheet/src/calculator/mixing.ts',
  kept = 'packages/sheet/src/layout/rows.ts',
  hidden = 'plugin/.mcp.json',
  text = (path: string): string => `content of ${path}\n`
const before = new Map([old, kept, hidden].map((path) => [path, fingerprint(text(path))])),
  move = { path: old, digest: fingerprint(text(old)), now, nowDigest: fingerprint(text(now)), reason: 'moved' }
let folder: string
const put = async (path: string, content = text(path)): Promise<void> => {
  await mkdir(dirname(join(folder, path)), { recursive: true })
  await writeFile(join(folder, path), content)
}
const gone = (path: string): Promise<void> => rm(join(folder, path))
beforeEach(async () => {
  folder = await realpath(await mkdtemp(join(tmpdir(), 'moves-')))
  for (const path of [kept, hidden, now]) await put(path)
})
afterEach(() => rm(folder, { recursive: true, force: true }))

it('M04 lets a file of the baseline be missing only for a recorded move to a file with the recorded content [cap:WORK-G1]', async () => {
  const { files, changed } = await filesAgainst(folder, before, [move])
  expect([...changed].sort()).toEqual([now, old].sort())
  expect(files.get(hidden)).toBe(before.get(hidden))
  await expect(filesAgainst(folder, before, [])).rejects.toMatchObject({ code: 'ENOENT' })
  await expect(filesAgainst(folder, before, [{ ...move, digest: fingerprint('other') }])).rejects.toMatchObject({
    cause: 'unproven move',
  })
})

it('M04 stops when the new file of a recorded move was edited afterwards or is gone [cap:WORK-G1]', async () => {
  await put(now, 'edited\n')
  await expect(filesAgainst(folder, before, [move])).rejects.toMatchObject({ cause: 'unproven move' })
  await gone(now)
  await expect(filesAgainst(folder, before, [move])).rejects.toMatchObject({ cause: 'unproven move' })
})

it.each([kept, hidden])('M04 stops when %s of the baseline was deleted and reports an edit of it', async (path) => {
  await put(path, 'edited\n')
  expect((await filesAgainst(folder, before, [move])).changed).toContain(path)
  await gone(path)
  await expect(filesAgainst(folder, before, [move])).rejects.toMatchObject({ code: 'ENOENT' })
})
