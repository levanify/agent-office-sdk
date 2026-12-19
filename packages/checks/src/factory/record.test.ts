import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { isThere } from '../../factory/closed/if-there.ts'
import { isKnownKind, owes } from '../../factory/mistakes/entry.ts'
import { readRecord } from '../../factory/mistakes/record.ts'
import { ourRepository } from './small-repository.ts'

describe('the record of mistakes', () => {
  it('M05 holds whole entries of known kinds, each with a place that exists', async () => {
    const record = await readRecord(ourRepository)
    expect(record.length).toBeGreaterThan(0)
    expect(record.filter(({ entry }) => !isKnownKind(entry.kind)).map(({ name }) => name)).toEqual([])
    const places = await Promise.all(record.map(async ({ name, entry }) => ({ name, there: await isThere(join(ourRepository, entry.startedIn)) })))
    expect(places.filter((place) => !place.there)).toEqual([])
  })
  it('M05 names a case for each mistake, and the case is still there', async () => {
    const record = await readRecord(ourRepository), gone = await Promise.all(record.map(async ({ name, entry }) => ({ name, is: (await readFile(join(ourRepository, entry.case.file), 'utf8')).includes(/[A-Z]\d\d (.+)$/.exec(entry.case.name)?.[1]?.replaceAll("'", "\\'") ?? '?') })))
    expect(gone.filter((one) => !one.is)).toEqual([])
  })
  it('M05 owes no prevention, except for mistakes that were repaired before the factory was there', async () => {
    const record = (await readRecord(ourRepository)).map((kept) => kept.entry), before = record.filter((entry) => entry.commit !== undefined)
    const open = record.filter((entry) => entry.commit === undefined && entry.prevention === null && owes(entry, false, [...before, ...record.filter((other) => other !== entry && other.commit === undefined)]) === 'prevention')
    expect(open.map((entry) => entry.mistake)).toEqual([])
  })
})
