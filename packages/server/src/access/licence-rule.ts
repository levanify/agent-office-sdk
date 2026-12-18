import type { ActionName } from '@office/core'

export interface Licence { readonly id: string; readonly customer: string; readonly issued: string; readonly lastDay: string }
export interface Ahead { readonly last: number; readonly held: number }
export interface Kept { readonly issued: number; readonly latest: number; readonly ahead: Ahead | undefined }
export interface Standing { readonly state: 'good' | 'ending' | 'ended'; readonly clock: 'right' | 'behind' | 'ahead'; readonly time: number; readonly daysLeft: number }

const minute = 60_000, hour = 60 * minute, day = 24 * hour
const untilOverEverywhere = 36 * hour, warnsBefore = 30 * day, smallStep = 5 * minute
export const endOf = ({ lastDay }: Licence): number => Date.parse(`${lastDay}T00:00:00Z`) + untilOverEverywhere

export const keptFor = (licence: Licence, kept: Kept | undefined): Kept => {
  const issued = Date.parse(licence.issued)
  return kept === undefined || issued > kept.issued ? { issued, latest: issued, ahead: undefined } : kept
}
export function look(kept: Kept, clock: number): Kept {
  const { issued, latest, ahead } = kept
  if (clock <= latest + day) return { issued, latest: Math.max(latest, clock), ahead: undefined }
  if (ahead === undefined || clock < ahead.last - hour) return { issued, latest, ahead: { last: clock, held: 0 } }
  const held = ahead.held + Math.min(hour, Math.max(0, clock - ahead.last))
  return held >= day ? { issued, latest: clock, ahead: undefined } : { issued, latest, ahead: { last: Math.max(ahead.last, clock), held } }
}
export function judge(licence: Licence, kept: Kept, clock: number): Standing {
  const seen = look(kept, clock), end = endOf(licence), time = seen.latest, likely = Math.max(time, clock)
  return {
    state: time >= end ? 'ended' : likely >= end - warnsBefore ? 'ending' : 'good', time, daysLeft: Math.max(0, Math.ceil((end - likely) / day)),
    clock: clock < time - smallStep ? 'behind' : seen.ahead !== undefined && clock >= end ? 'ahead' : 'right',
  }
}

const inWords = (at: number): string => new Intl.DateTimeFormat('en-GB', { timeZone: 'UTC', day: 'numeric', month: 'long', year: 'numeric' }).format(at)
const lastDayOf = ({ lastDay }: Licence): string => inWords(Date.parse(lastDay))
export const refusalText = (licence: Licence): string =>
  `The licence of ${licence.customer} for this server ended on ${lastDayOf(licence)}, so files cannot be changed. They can still be opened, downloaded and exported. Ask the person who looks after this server to put in a new licence`
export function noticeText(licence: Licence, { state, clock, time, daysLeft }: Standing, now: number): string | undefined {
  const { customer } = licence, last = lastDayOf(licence), renew = `Ask the company that sold you this software for a new licence file for ${customer}`
  const ended = `The licence of ${customer} ended on ${last}. Files can still be opened, downloaded and exported, and nobody can change them. ${renew}`
  if (clock === 'behind') return `The clock of this server says ${inWords(now)}, but it has been ${inWords(time)} already, so we count from there. Set the clock right. ${state === 'ended' ? ended : `The licence of ${customer} goes until ${last}`}`
  if (state === 'ended') return ended
  if (clock === 'ahead') return `The clock of this server says ${inWords(now)}, and the licence of ${customer} went until ${last}. If the clock is wrong, set it right now. If it is right, files can be changed for one more day. ${renew}`
  return state === 'ending' ? `The licence of ${customer} goes until ${last}. ${daysLeft === 1 ? 'One day is' : `${daysLeft} days are`} left. After that, files can be opened and downloaded, and not changed. ${renew}` : undefined
}

const stops: ReadonlySet<ActionName> = new Set<ActionName>(['create', 'upload', 'edit', 'undo', 'merge'])
export const changesFiles = (name: ActionName, input: unknown): boolean => stops.has(name) || (name === 'restore' && typeof input === 'object' && input !== null && 'revision' in input && input.revision !== undefined)
