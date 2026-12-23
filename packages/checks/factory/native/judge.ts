import type { Outcome } from './drive.ts'
import { factsIn } from './facts.ts'
import type { Facts, Scalar } from './parts.ts'
import type { Page } from './pdf-words.ts'
import { type Claim, reopened, type Specimen } from './specimen.ts'

export const missing = '(not there)'
export interface Compared {
  readonly line: string
  readonly caps: readonly string[]
  readonly fixture: string
  readonly at: string
  readonly operation: string
  readonly expected: Scalar
  readonly actual: Scalar
}
export const same = ({ expected, actual }: Pick<Compared, 'expected' | 'actual'>): boolean => expected === actual

export function caught(
  trap: NonNullable<Specimen['trap']>,
  outcome: Outcome['kind'],
  rows: readonly Compared[],
): boolean {
  if (trap === 'damaged file') return outcome === 'refused' || outcome === 'dialog'
  if (outcome !== 'saved' || rows.length === 0) return false
  return trap === 'false saved result' ? rows.every(same) : !rows.some(same)
}

const readAs = (expected: Scalar, said: string | undefined): Scalar =>
  said === undefined
    ? missing
    : typeof expected === 'number' && said.trim() !== '' && Number.isFinite(Number(said))
      ? Number(said)
      : typeof expected === 'boolean' && /^(true|false)$/.test(said)
        ? said === 'true'
        : said.replaceAll('\r', '\n').replace(/\n$/, '')
function fromFile(specimen: Specimen, claim: Claim, facts: Facts, who: string): readonly Compared[] {
  return Object.entries(claim.file ?? {}).map(([key, expected]) => ({
    line: claim.line,
    caps: claim.caps ?? [],
    fixture: specimen.name,
    at: key + ' · ' + who,
    operation: claim.did,
    expected,
    actual: facts.get(key) ?? missing,
  }))
}
export function beforeOffice(specimen: Specimen, made: Uint8Array): readonly Compared[] {
  if (specimen.ending !== undefined) return []
  const facts = factsIn[specimen.program](made)
  return specimen.claims.flatMap((claim) => fromFile(specimen, claim, facts, 'as we wrote it'))
}
export interface Seen {
  readonly saved: Uint8Array
  readonly live: Readonly<Record<string, string>>
  readonly pages: readonly Page[]
}
function onPaper(key: string, pages: readonly Page[]): Scalar {
  if (key === 'pages') return pages.length
  const broken = /^page (\d+) breaks a word$/.exec(key)?.[1]
  if (broken !== undefined) return /\p{Ll}[-\u00AD\u2010]\s*\n\s*\p{Ll}/u.test(pages[Number(broken) - 1]?.text ?? '')
  const { page, asked, words } = /^page (?<page>\d+) (?<asked>says|colour behind) (?<words>.+)$/.exec(key)?.groups ?? {}
  if (page === undefined || words === undefined) throw new Error('Nothing on paper is called ' + key)
  const one = pages[Number(page) - 1]
  return asked === 'says' ? (one?.text ?? '').replace(/\s+/g, ' ').includes(words) : (one?.behind(words) ?? missing)
}
export function byOffice(specimen: Specimen, { saved, live, pages }: Seen): readonly Compared[] {
  const read = factsIn[specimen.program],
    office = specimen.savesInPlace === true ? undefined : read(saved),
    ours = read(reopened(specimen.program, saved, specimen.savesInPlace === true ? specimen.ending : undefined))
  return specimen.claims.flatMap((claim) => [
    ...(office === undefined ? [] : fromFile(specimen, claim, office, 'saved by Office')),
    ...fromFile(specimen, claim, ours, 'reopened by us'),
    ...Object.entries(claim.live ?? {}).map(([key, expected]) => ({
      line: claim.line,
      caps: claim.caps ?? [],
      fixture: specimen.name,
      at: key + ' · on screen in Office',
      operation: claim.did,
      expected,
      actual: readAs(expected, live[key]),
    })),
    ...Object.entries(claim.printed ?? {}).map(([key, expected]) => ({
      line: claim.line,
      caps: claim.caps ?? [],
      fixture: specimen.name,
      at: key + ' · in the PDF from Office',
      operation: claim.did,
      expected,
      actual: onPaper(key, pages),
    })),
  ])
}
