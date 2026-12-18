import { describe, expect, it } from 'vitest'
import { changesFiles, endOf, judge, keptFor, look, noticeText, refusalText, type Kept, type Licence } from './licence-rule.ts'

const hour = 3_600_000, day = 24 * hour, at = (text: string): number => Date.parse(text)
const licence: Readonly<Licence> = { id: 'l1', customer: 'Acme', issued: '2027-01-01T00:00:00Z', lastDay: '2027-06-30' }
const seenAt = (latest: number): Kept => ({ issued: Date.parse(licence.issued), latest, ahead: undefined })
const running = (kept: Kept, from: number, hours: number): Kept => {
  let now = kept
  for (let passed = 0; passed <= hours * 6; passed++) now = look(now, from + passed * hour / 6)
  return now
}

describe('V03 the time that a licence is measured with', () => {
  const end = endOf(licence)
  it('V03 is good until the last day is over everywhere on earth', () => {
    expect(judge(licence, seenAt(at('2027-03-01T00:00:00Z')), at('2027-03-01T00:10:00Z'))).toMatchObject({ state: 'good', clock: 'right' })
    expect(judge(licence, seenAt(at('2027-07-01T11:00:00Z')), at('2027-07-01T11:59:59Z')).state).toBe('ending')
    expect(judge(licence, seenAt(at('2027-07-01T11:00:00Z')), at('2027-07-01T12:00:00Z')).state).toBe('ended')
  })
  it('V03 warns from 30 days before, and says how many are left', () => {
    expect(judge(licence, seenAt(end - 30 * day - hour), end - 30 * day - 1).state).toBe('good')
    const standing = judge(licence, seenAt(end - 30 * day - hour), end - 30 * day)
    expect(standing).toMatchObject({ state: 'ending', daysLeft: 30 })
    expect(noticeText(licence, standing, end - 30 * day)).toContain('goes until 30 June 2027. 30 days are left')
    expect(noticeText(licence, judge(licence, seenAt(end - hour), end - hour), end - hour)).toContain('One day is left')
    expect(noticeText(licence, judge(licence, seenAt(end - 60 * day), end - 60 * day), end - 60 * day)).toBeUndefined()
  })
  it('V03 goes on from the latest time it knows when the clock was set back, and says so', () => {
    const kept = seenAt(end + hour), back = at('2027-02-01T00:00:00Z'), standing = judge(licence, kept, back)
    expect(standing).toMatchObject({ state: 'ended', clock: 'behind', time: end + hour })
    expect(noticeText(licence, standing, back)).toContain('The clock of this server says 1 February 2027, but it has been 1 July 2027 already')
    expect(look(kept, back)).toEqual(kept)
  })
  it('V03 does not complain about a clock that was corrected by a few seconds', () => {
    const now = at('2027-03-01T00:00:00Z')
    expect(judge(licence, seenAt(now), now - 30_000)).toMatchObject({ state: 'good', clock: 'right', time: now })
  })
  it('V03 lets people go on for one day when the clock jumps past the end, and stops then', () => {
    const before = at('2027-03-01T00:00:00Z'), after = at('2029-01-01T00:00:00Z'), first = look(seenAt(before), after)
    expect(judge(licence, first, after)).toMatchObject({ state: 'ending', clock: 'ahead', time: before })
    expect(noticeText(licence, judge(licence, first, after), after)).toContain('files can be changed for one more day')
    expect(judge(licence, running(first, after, 23), after + 23 * hour).state).toBe('ending')
    expect(judge(licence, running(first, after, 24), after + 24 * hour)).toMatchObject({ state: 'ended', clock: 'right' })
  })
  it('V03 forgets a jump when the clock is put right within the day', () => {
    const before = at('2027-03-01T00:00:00Z'), jumped = running(look(seenAt(before), at('2099-01-01T00:00:00Z')), at('2099-01-01T00:00:00Z'), 20), right = look(jumped, before + 21 * hour)
    expect(right).toEqual(seenAt(before + 21 * hour))
    expect(judge(licence, right, before + 21 * hour)).toMatchObject({ state: 'good', clock: 'right' })
  })
  it('V03 begins the day anew when the clock moves to another wrong time', () => {
    const before = at('2027-03-01T00:00:00Z'), first = running(look(seenAt(before), at('2099-01-01T00:00:00Z')), at('2099-01-01T00:00:00Z'), 23)
    expect(look(first, at('2062-01-01T00:00:00Z'))).toEqual({ ...seenAt(before), ahead: { last: at('2062-01-01T00:00:00Z'), held: 0 } })
    expect(look(look(seenAt(before), at('2099-01-01T00:00:00Z')), at('2100-01-01T00:00:00Z')).latest).toBe(before)
  })
  it('V03 counts the day of a server that runs only in office hours', () => {
    let kept = seenAt(at('2027-06-25T17:00:00Z')), days = 0
    for (let morning = at('2027-09-06T08:00:00Z'); judge(licence, kept, morning).state !== 'ended'; morning += day) { kept = running(look(kept, morning), morning, 9); days++ }
    expect(days).toBe(3)
  })
  it('V03 ends for a server that is switched on for a few minutes at a time', () => {
    let kept = seenAt(at('2027-06-25T17:00:00Z')), starts = 0
    for (let now = at('2027-09-06T08:00:00Z'); judge(licence, kept, now).state !== 'ended'; now += 7 * day) { kept = look(kept, now); starts++ }
    expect(starts).toBe(24)
  })
  it('V03 keeps a licence ended that ended while the server ran, also after months switched off', () => {
    expect(judge(licence, seenAt(end + hour), end + 200 * day).state).toBe('ended')
  })
  it('V03 starts again from the day of a newer licence, and not from an older one', () => {
    const wrong = seenAt(at('2060-01-01T00:00:00Z')), newer: Licence = { ...licence, id: 'l2', issued: '2027-03-02T00:00:00Z' }
    expect(judge(licence, keptFor(licence, wrong), at('2027-03-02T09:00:00Z')).state).toBe('ended')
    expect(judge(newer, keptFor(newer, wrong), at('2027-03-02T09:00:00Z'))).toMatchObject({ state: 'good', clock: 'right' })
    const now = keptFor(newer, wrong)
    expect(keptFor(licence, now)).toEqual(now)
  })
  it('V03 says what ended, when, and whom to ask', () => {
    expect(refusalText(licence)).toBe('The licence of Acme for this server ended on 30 June 2027, so files cannot be changed. They can still be opened, downloaded and exported. Ask the person who looks after this server to put in a new licence')
  })
  it('V03 stops what changes files, and nothing else', () => {
    for (const name of ['create', 'upload', 'edit', 'undo', 'merge'] as const) expect(changesFiles(name, {})).toBe(true)
    for (const name of ['search', 'fetch', 'download', 'open', 'share', 'delete', 'decide'] as const) expect(changesFiles(name, {})).toBe(false)
    expect(changesFiles('restore', { id: 'a_1', revision: 3 })).toBe(true)
    expect(changesFiles('restore', { id: 'a_1', revision: undefined })).toBe(false)
  })
})
