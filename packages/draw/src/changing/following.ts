import { refuse, type Context, type LinkedRange, type LinkedValue, type Refusal } from '@office/core'
import type { Link } from '../model/margin.ts'

type Cited = Pick<Link, 'mark' | 'address'>
export const sourceOfLink = (link: Cited): string => { const [place, print] = link.mark.split('|'); return print === undefined || place === undefined || place === '' ? link.address : place }
export const newestOf = ({ linked }: Pick<Context, 'linked'>, link: Pick<Link, 'artifact' | 'mark' | 'address' | 'revision'>): ReturnType<Context['linked']> => linked(link.artifact, sourceOfLink(link), link.revision)
const behindPlace = (mark: string): string => mark.slice(Math.max(0, mark.indexOf('|')))
export const saysTheSame = (mark: string, now: string): boolean => behindPlace(mark) === behindPlace(now)
const withoutItsName = (mark: string): string => mark.split('|', 2).join('|')
export const readsTheSame = (mark: string, now: string): boolean => withoutItsName(mark) === withoutItsName(now)

const placeIn = (mark: string): string => mark.split('|')[0] ?? ''
interface Called { readonly rows: string; readonly columns: string }
function calledIn(mark: string): Called | undefined { const [rows, columns] = mark.split('|')[2]?.split('.') ?? []; return rows === undefined || columns === undefined ? undefined : { rows, columns } }
export const amountOf = (value: LinkedValue | undefined): Link['value'] => (value?.kind === 'number' ? value.number : value?.kind === 'text' ? value.text : null)
export const isMissing = (now: LinkedRange): boolean => now.rows.length === 1 && now.rows[0]?.length === 1 && now.rows[0][0]?.kind === 'missing'
function comesAlong(link: Link, now: LinkedRange, beside: readonly Link[]): { readonly rows: boolean; readonly columns: boolean } {
  const { feeds } = link, fed = beside.flatMap((l) => l.feeds ?? []), names = feeds?.part === 'columns' || fed.some((f) => f.part === 'name' && feeds?.series.every((s) => f.series.includes(s)) === true), labels = fed.some((f) => f.part === 'labels' || f.part === 'table')
  const inRows = feeds?.across === true || feeds?.part !== 'columns' && now.rows.length === 1
  return inRows ? { rows: names, columns: labels } : { rows: labels, columns: names }
}
const ofNumbers: ReadonlySet<string | undefined> = new Set(['columns', 'values', 'x', 'y', 'size', undefined])
export function isAnother(link: Link, now: LinkedRange, beside: readonly Link[] = []): boolean {
  const was = calledIn(link.mark), is = calledIn(now.mark)
  if (was === undefined || is === undefined || !ofNumbers.has(link.feeds?.part)) return false
  const isChart = link.kind === 'embeds', along = isChart ? comesAlong(link, now, beside) : { rows: false, columns: false }
  return (was.rows !== is.rows && !along.rows || was.columns !== is.columns && !along.columns) && (isChart || now.hasMoved === true || placeIn(link.mark) !== placeIn(now.mark) || amountOf(now.rows[0]?.[0]) !== link.value)
}
export const calledOther = (place: string, now: LinkedRange): Refusal<'unconfirmed'> =>
  refuse('unconfirmed', `The cell behind the number at ${place}, now ${now.at ?? now.address}, has other labels beside and above it than when it was linked, so it may be another number. It says ${now.shown[0]?.[0] ?? ''}. Link the right cell again, or ask a person and then add "oldIsFine": true`)

export interface LinkStatus {
  readonly id: string
  readonly at: string
  readonly artifact: string
  readonly address: string
  readonly saved: string
  readonly revision: number
  readonly latestRevision?: number
  readonly latestAddress?: string
  readonly state: 'not_checked_yet' | 'gone' | 'unconfirmed' | 'changed' | 'current'
}
export function linkStatus(context: Pick<Context, 'linked'>, link: Link, at: string, beside: readonly Link[]): LinkStatus {
  const { id, artifact, address, revision, shown } = link, saved = { id, at, artifact, address, revision, saved: shown }
  const now = newestOf(context, link)
  if (now === undefined) return { ...saved, state: 'not_checked_yet' }
  if (now === 'gone' || isMissing(now)) return { ...saved, state: 'gone' }
  const state = now.old || isAnother(link, now, beside) ? 'unconfirmed' : saysTheSame(link.mark, now.mark) ? 'current' : 'changed'
  return { ...saved, latestRevision: now.revision, latestAddress: now.at ?? now.address, state }
}
