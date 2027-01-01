import { CannotStart } from '@office/server'
import { it, expect } from 'vitest'
import { Effect } from 'effect'
import type { Environment } from './environment.ts'
import { readSettings } from './settings.ts'

it('V01 installs PDF pages independently and rejects ambiguous choices before any file access [cap:WORK-H4]', async () => {
  const files: string[] = []
  const run = (options: Environment) =>
    Effect.runPromise(
      readSettings(
        {
          OFFICE_DATABASE: 'postgres://office_owner@database:5432/office',
          OFFICE_DATABASE_PASSWORD_FILE: '/test',
          OFFICE_ADDRESS: 'http://localhost:4100',
          OFFICE_FILES: '/data/files',
          ...options,
        },
        (path) =>
          Effect.sync(() => {
            files.push(path)
            return 'fixture'
          }),
        undefined,
      ),
    )
  const original = await run({})
  expect('pdfPages' in original).toBe(false)
  const result = await run({ OFFICE_PDF_PAGES: 'true' }).catch((error: unknown) => {
    if (error instanceof CannotStart) return undefined
    throw error
  })
  expect(result !== undefined).toBe(true)
  expect(result).toEqual({ ...original, pdfPages: true })
  expect(await run({ OFFICE_PDF_PAGES: 'false' })).toEqual(original)
  expect(await run({})).toEqual(original)
  files.length = 0
  for (const option of ['', 'false ', ' true', '1', 'TRUE', 'private-input']) {
    const failure: unknown = await run({ OFFICE_PDF_PAGES: option }).catch((error: unknown) => {
      if (error instanceof CannotStart) return error
      throw error
    })
    expect(failure).toBeInstanceOf(CannotStart)
    if (!(failure instanceof CannotStart)) throw Error('Expected startup refusal')
    expect(failure.message.includes('OFFICE_PDF_PAGES')).toBe(true)
    expect(failure.message.includes('private-input')).toBe(false)
  }
  expect(files).toEqual([])
})
