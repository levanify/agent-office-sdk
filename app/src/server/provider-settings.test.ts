import { CannotStart } from '@office/server'
import { expect, it } from 'vitest'
import { readSettings, type Environment } from './settings.ts'

const configured = (options: Environment) =>
  readSettings(
    {
      OFFICE_DATABASE: 'postgres://office_owner@database:5432/office',
      OFFICE_DATABASE_PASSWORD_FILE: '/test',
      OFFICE_ADDRESS: 'http://localhost:4100',
      OFFICE_FILES: '/data/files',
      ...options,
    },
    async () => Promise.resolve('fixture'),
    undefined,
  )

it('V01 enables Board and contact providers independently without publishing edits [cap:WORK-H4]', async () => {
  const original = await configured({})
  expect('boardFrames' in original || 'contactTables' in original || 'announced' in original).toBe(false)
  const enabled = await configured({ OFFICE_BOARD_FRAMES: 'true', OFFICE_CONTACT_TABLES: 'true' }).catch(
    (error: unknown) => {
      if (error instanceof CannotStart) return undefined
      throw error
    },
  )
  expect(enabled !== undefined).toBe(true)
  expect(await configured({ OFFICE_BOARD_FRAMES: 'false', OFFICE_CONTACT_TABLES: 'false' })).toEqual(original)
  expect(await configured({ OFFICE_BOARD_FRAMES: 'true' })).toEqual({ ...original, boardFrames: true })
  expect(await configured({ OFFICE_CONTACT_TABLES: 'true', OFFICE_BOARD_FRAMES: 'false' })).toEqual({
    ...original,
    contactTables: true,
  })
  expect(enabled).toEqual({
    ...original,
    boardFrames: true,
    contactTables: true,
  })
  expect(await configured({})).toEqual(original)
})

it('V01 rejects malformed provider switches before reading server files [cap:WORK-H4]', async () => {
  for (const name of ['OFFICE_BOARD_FRAMES', 'OFFICE_CONTACT_TABLES']) {
    for (const mode of ['', '1', 'true ', ' false', 'TRUE', 'unexpected-value']) {
      const reads: string[] = []
      const settings = readSettings(
        { [name]: mode, OFFICE_DATABASE_PASSWORD_FILE: '/test' },
        async (path) => {
          reads.push(path)
          return Promise.resolve('fixture')
        },
        undefined,
      )
      const error: unknown = await settings.catch((failure: unknown) => {
        if (failure instanceof CannotStart) return failure
        throw failure
      })
      expect(error).toBeInstanceOf(CannotStart)
      if (!(error instanceof CannotStart)) throw new Error('Expected invalid configuration')
      expect(error.message.includes(name)).toBe(true)
      expect(error.message.includes('unexpected-value')).toBe(false)
      expect(reads).toEqual([])
    }
  }
})
