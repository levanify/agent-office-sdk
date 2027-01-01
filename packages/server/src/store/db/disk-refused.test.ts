import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Effect, Stream } from 'effect'
import { filesOnDisk as forPromises, outsideListIn as listForPromises } from '../../promises/storage.ts'
import { promised } from '../../promises/promised.ts'
import { outsideListIn } from './outside-list.ts'
import { filesOnDisk } from './stored-file.ts'
import { asItCame, DiskRefused, isClash, onDisk } from './trouble.ts'

const fullDisk = (): Error => Object.assign(new Error('ENOSPC: no space left on device, write'), { code: 'ENOSPC' })

it('V02 says by name that the disk refused, with the words and the code of the disk [cap:WORK-H1]', async () => {
  const full = fullDisk()
  const refused = await Effect.runPromise(Effect.flip(onDisk(() => Promise.reject(full))))
  expect(refused).toBeInstanceOf(DiskRefused)
  expect(refused).toMatchObject({ message: full.message, code: 'ENOSPC' })
  expect(refused.cause).toBe(full)
  expect(refused.stack).toContain(full.message)
  expect(isClash(refused)).toBe(false)
})
it('V02 gives a program with promises the error of the disk itself [cap:WORK-H1]', async () => {
  const full = fullDisk()
  await expect(promised(() => onDisk(() => Promise.reject(full)))()).rejects.toBe(full)
  expect(await promised(() => onDisk(() => Promise.resolve('here')))()).toBe('here')
  const neverFails: Effect.Effect<string> = asItCame(onDisk(() => Promise.resolve('here')))
  expect(await Effect.runPromise(neverFails)).toBe('here')
})
it('V02 names the disk in every step of the files and of the list outside, and keeps its own error for promises [cap:WORK-H1]', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-disk-'))
  try {
    const inTheWay = join(folder, 'a-file')
    await writeFile(inTheWay, '')
    const files = filesOnDisk(inTheWay),
      list = outsideListIn({ list: join(inTheWay, 'list'), number: join(inTheWay, 'number') }),
      steps: readonly Effect.Effect<unknown, unknown>[] = [
        files.put('org', 'a_1', new Uint8Array()),
        files.get('org', 'org/a_1/1'),
        Stream.runCollect(files.writtenBefore('org', new Date(0))),
      ]
    for (const step of steps) expect(await Effect.runPromise(Effect.flip(step))).toBeInstanceOf(DiskRefused)
    await expect(Effect.runPromise(list.lastOfEach())).rejects.toMatchObject({ code: 'ENOTDIR' })
    const old = forPromises(inTheWay),
      oldList = listForPromises({ list: join(inTheWay, 'list'), number: join(inTheWay, 'number') })
    for (const ask of [
      () => old.put('org', 'a_1', new Uint8Array()),
      () => old.get('org', 'org/a_1/1'),
      () => Array.fromAsync(old.writtenBefore('org', new Date(0))),
      () => oldList.lastOfEach(),
    ]) {
      await expect(ask()).rejects.toMatchObject({ code: 'ENOTDIR' })
      await expect(ask()).rejects.not.toBeInstanceOf(DiskRefused)
    }
  } finally {
    await rm(folder, { recursive: true })
  }
})
