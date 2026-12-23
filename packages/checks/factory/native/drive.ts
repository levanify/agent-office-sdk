import { basename } from 'node:path'
import { programs, type Program } from './programs.data.ts'

export interface Window {
  readonly id: number
  readonly title: string
  readonly layer: number
}
export interface Papers {
  readonly source: string
  readonly saved: string
  readonly printed: string
}
export interface Asking {
  readonly savesInPlace?: boolean
  readonly triesProtection?: boolean
  readonly key: string
  readonly shown: readonly string[]
}
export interface Ended {
  readonly code: number
  readonly out: string
  readonly says: string
}
export interface Running {
  readonly ended: () => Ended | undefined
  readonly stop: () => void
}
export interface Desk {
  readonly windows: (program: Program) => readonly Window[]
  readonly openNames: (program: Program) => readonly string[]
  readonly start: (program: Program, papers: Papers, asked: Asking) => Running
  readonly close: (program: Program, name: string) => void
  readonly now: () => number
  readonly pause: (milliseconds: number) => Promise<void>
}
export type Outcome =
  | { readonly kind: 'saved'; readonly live: Readonly<Record<string, string>> }
  | { readonly kind: 'refused'; readonly says: string }
  | { readonly kind: 'access'; readonly title: string }
  | { readonly kind: 'dialog'; readonly title: string }
  | { readonly kind: 'too slow'; readonly seconds: number }

const access = (program: Program, { title }: Window): boolean =>
  title === 'Grant File Access' || (program === 'Excel' && title === 'Open')
const stem = (path: string): string => basename(path).replace(/\.[a-z]+$/, '')

export function readRecords(out: string): Readonly<Record<string, string>> {
  return Object.fromEntries(
    out
      .replace(/\n$/, '')
      .split('\u001E')
      .flatMap((one) => {
        const at = one.indexOf('\u001F')
        return at < 1 ? [] : [[one.slice(0, at), one.slice(at + 1)] as const]
      }),
  )
}

export interface Ask {
  readonly program: Program
  readonly papers: Papers
  readonly asked: Asking
  readonly limit: number
  readonly patience: number
}
export async function capture(desk: Desk, { program, papers, asked, limit, patience }: Ask): Promise<Outcome> {
  const before = new Set(desk.windows(program).map(({ id }) => id)),
    own = new Set([papers.source, papers.saved, papers.printed].flatMap((path) => [basename(path), stem(path)]))
  const strange = (): readonly Window[] =>
    desk.windows(program).filter((one) => !before.has(one.id) && !own.has(one.title.replace(/ {2}[-\u2013].*$/, '')))
  const began = desk.now(),
    running = desk.start(program, papers, asked),
    since = new Map<number, number>()
  for (;;) {
    const ended = running.ended(),
      showing = strange(),
      now = desk.now(),
      wantsAccess = showing.find((one) => access(program, one))
    if (wantsAccess !== undefined) {
      running.stop()
      return { kind: 'access', title: wantsAccess.title }
    }
    for (const id of since.keys()) if (!showing.some((one) => one.id === id)) since.delete(id)
    for (const { id } of showing) if (!since.has(id)) since.set(id, now)
    const waiting = showing.find(({ id }) => now - (since.get(id) ?? now) >= patience)
    if (waiting !== undefined) {
      running.stop()
      return { kind: 'dialog', title: waiting.title }
    }
    if (ended !== undefined && showing.every(({ title, layer }) => title === '' && layer === 0 && ended.code === 0))
      return after(desk, program, papers, ended)
    if (now - began >= limit) {
      running.stop()
      return { kind: 'too slow', seconds: Math.round(limit / 1000) }
    }
    await desk.pause(250)
  }
}
export function closeOwn(desk: Desk, program: Program, papers: Papers): void {
  const mine = [papers.source, papers.saved, papers.printed].map((path) => basename(path))
  for (const name of desk.openNames(program)) if (mine.includes(name)) desk.close(program, name)
}
function after(desk: Desk, program: Program, papers: Papers, ended: Ended): Outcome {
  closeOwn(desk, program, papers)
  if (ended.code !== 0) return { kind: 'refused', says: ended.says.trim() }
  const live = readRecords(ended.out)
  return live['opened as'] === undefined
    ? { kind: 'refused', says: 'It answered without opening the file' }
    : { kind: 'saved', live }
}
export const mayGoOn = (outcome: Outcome): boolean => outcome.kind === 'saved' || outcome.kind === 'refused'
export const says = (program: Program, outcome: Outcome): string => {
  const name = programs[program].owner
  switch (outcome.kind) {
    case 'saved':
      return 'saved by ' + name
    case 'refused':
      return name + ' refused it: ' + outcome.says
    case 'access':
      return name + ' asks for access to the file in a window called "' + outcome.title + '". A person must answer it'
    case 'dialog':
      return name + ' shows a window called "' + outcome.title + '" and waits. A person must answer it'
    case 'too slow':
      return name + ' did not finish in ' + outcome.seconds + ' seconds'
  }
}
