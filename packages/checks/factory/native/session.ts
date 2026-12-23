import { faultsInWords, faultsOfFile } from '@office/ooxml'
import { capture, closeOwn, type Desk, mayGoOn, type Outcome, says, type Window } from './drive.ts'
import { programs, type Program } from './programs.data.ts'
import { shownIn, type Specimen, unlocked } from './specimen.ts'
import { sha } from './digest.ts'
import type { Capture, Store } from './store.ts'

export type Stopped = { readonly program: Program; readonly why: string }
export interface Limits {
  readonly each: number
  readonly patience: number
}
export interface Told {
  readonly say: (line: string) => void
}
const waiting = (program: Program, windows: readonly Window[]): Window | undefined =>
  windows.find(
    ({ title, layer }) =>
      (title === '' && layer > 0) || title === 'Grant File Access' || (program === 'Excel' && title === 'Open'),
  )
export function blockedBy(desk: Desk, program: Program): Stopped | undefined {
  const one = waiting(program, desk.windows(program))
  return one === undefined
    ? undefined
    : {
        program,
        why:
          programs[program].owner + ' already shows a window called "' + one.title + '". A person must answer it first',
      }
}
const apps = ['Word', 'PowerPoint', 'Excel'] as const
export const inOrder = (all: readonly Specimen[]): readonly (readonly [Program, readonly Specimen[]])[] =>
  [false, true].flatMap((last) =>
    apps.map(
      (program) =>
        [program, all.filter((one) => one.program === program && (one.trap === 'damaged file') === last)] as const,
    ),
  )

async function structureFaults(specimen: Specimen, bytes: Uint8Array): Promise<string> {
  if (specimen.trap === 'damaged file' || specimen.ending !== undefined) return ''
  return faultsInWords(faultsOfFile(await unlocked(specimen, bytes)))
}

interface Captured {
  readonly captures: ReadonlyMap<string, Capture>
  readonly stopped: readonly Stopped[]
}
export async function captureAll(
  desk: Desk,
  store: Store,
  all: readonly Specimen[],
  limits: Limits,
  told: Told,
): Promise<Captured> {
  const captures = new Map<string, Capture>(),
    stopped: Stopped[] = []
  for (const [program, own] of inOrder(all)) {
    if (own.length === 0) continue
    const one = await store.alone(program, () => captureEach(desk, store, [program, own], limits, told))
    for (const [place, capture] of one.captures) captures.set(place, capture)
    stopped.push(...one.stopped)
  }
  return { captures, stopped }
}
async function captureEach(
  desk: Desk,
  store: Store,
  [program, own]: readonly [Program, readonly Specimen[]],
  { each, patience }: Limits,
  { say }: Told,
): Promise<Captured> {
  const captures = new Map<string, Capture>(),
    stopped: Stopped[] = []
  for (const specimen of own) {
    const bytes = specimen.make(),
      input = sha(bytes),
      done = store.current(specimen, input),
      place = program + '/' + specimen.name
    if (done !== undefined) {
      captures.set(place, done)
      continue
    }
    const blocked = blockedBy(desk, program)
    if (blocked !== undefined) {
      stopped.push(blocked)
      say(blocked.why)
      break
    }
    const faults = await structureFaults(specimen, bytes)
    if (faults !== '') {
      const why = place + ' was not opened: ' + faults
      stopped.push({ program, why })
      say(why)
      continue
    }
    const papers = store.papers(program, specimen.ending, specimen.savesInPlace)
    closeOwn(desk, program, papers)
    store.lay(program, papers, bytes)
    const outcome = await capture(desk, {
      program,
      papers,
      asked: {
        key: specimen.password ?? '',
        shown: shownIn(specimen),
        savesInPlace: specimen.savesInPlace ?? false,
        triesProtection: specimen.tries !== undefined,
      },
      limit: each,
      patience,
    })
    const kept = store.keep(specimen, input, papers, outcome)
    captures.set(place, kept)
    say(place + ': ' + says(program, kept.outcome))
    if (!mayGoOn(outcome)) {
      stopped.push({ program, why: says(program, outcome) })
      break
    }
  }
  return { captures, stopped }
}

export interface Asked extends Limits {
  readonly person: number
}
export async function askForAccess(
  desk: Desk,
  store: Store,
  { program, ending, make }: Pick<Specimen, 'program' | 'ending' | 'make'>,
  { each, patience, person }: Asked,
  { say }: Told,
): Promise<'ready' | 'nobody answered' | Outcome> {
  const papers = store.papers(program, ending),
    bytes = make()
  closeOwn(desk, program, papers)
  store.lay(program, papers, bytes)
  const running = desk.start(program, papers, { key: '', shown: [] }),
    began = desk.now()
  let shown = ''
  for (;;) {
    const ended = running.ended(),
      title = waiting(program, desk.windows(program))?.title ?? ''
    if (title !== '' && title !== shown) say(program + ' asks in a window called "' + title + '"')
    shown = title
    if (ended !== undefined) {
      if (ended.code !== 0) return { kind: 'refused', says: ended.says.trim() }
      break
    }
    if (desk.now() - began > person) {
      running.stop()
      return 'nobody answered'
    }
    await desk.pause(500)
  }
  store.lay(program, papers, bytes)
  const again = await capture(desk, { program, papers, asked: { key: '', shown: [] }, limit: each, patience })
  return again.kind === 'saved' ? 'ready' : again
}
