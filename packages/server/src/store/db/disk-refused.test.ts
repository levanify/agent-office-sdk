import { expect, it } from 'vitest'
import { Effect } from 'effect'
import { promised } from '../../promises/promised.ts'
import { DiskRefused, isClash, onDisk } from './trouble.ts'

const fullDisk = (): Error => Object.assign(new Error('ENOSPC: no space left on device, write'), { code: 'ENOSPC' })

it('V02 says by name that the disk refused, with the words and the code of the disk', async () => {
  const full = fullDisk()
  const refused = await Effect.runPromise(Effect.flip(onDisk(() => Promise.reject(full))))
  expect(refused).toBeInstanceOf(DiskRefused)
  expect(refused).toMatchObject({ message: full.message, code: 'ENOSPC' })
  expect(refused.cause).toBe(full)
  expect(refused.stack).toContain(full.message)
  expect(isClash(refused)).toBe(false)
})
it('V02 gives a program with promises the error of the disk itself', async () => {
  const full = fullDisk()
  await expect(promised(() => onDisk(() => Promise.reject(full)))()).rejects.toBe(full)
  expect(await promised(() => onDisk(() => Promise.resolve('here')))()).toBe('here')
})
