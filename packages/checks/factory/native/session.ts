import { capture, type Desk, mayGoOn, type Outcome, type Papers, says, type Window } from './drive.ts'
import { programs, type Program } from './programs.data.ts'
import { shownIn, type Specimen } from './specimen.ts'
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
  windows.find(({ title }) => title === '' || title === 'Grant File Access' || (program === 'Excel' && title === 'Open'))
export function blockedBy(desk: Desk, program: Program): Stopped | undefined {
  const one = waiting(program, desk.windows(program))
  return one === undefined
    ? undefined
    : { program, why: programs[program].owner + ' already shows a window called "' + one.title + '". A person must answer it first' }
}
export const inOrder = (all: readonly Specimen[], program: Program): readonly Specimen[] => {
  const own = all.filter((one) => one.program === program)
  return [...own.filter(({ broken }) => broken !== true), ...own.filter(({ broken }) => broken === true)]
}

export async function captureAll(
  desk: Desk,
  store: Store,
  all: readonly Specimen[],
  { each, patience }: Limits,
  { say }: Told,
): Promise<{ readonly captures: ReadonlyMap<string, Capture>; readonly stopped: readonly Stopped[] }> {
  const captures = new Map<string, Capture>(),
    stopped: Stopped[] = []
  for (const program of ['Word', 'PowerPoint', 'Excel'] as const) {
    for (const specimen of inOrder(all, program)) {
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
      const papers = store.papers(specimen, input)
      store.lay(papers, bytes)
      const outcome = await capture(desk, { program, papers, asked: shownIn(specimen), limit: each, patience })
      captures.set(place, store.keep(specimen, input, papers, outcome))
      say(place + ': ' + says(program, outcome))
      if (!mayGoOn(outcome)) {
        stopped.push({ program, why: says(program, outcome) })
        break
      }
    }
  }
  return { captures, stopped }
}

export async function askForAccess(
  desk: Desk,
  program: Program,
  { first, second }: { readonly first: Papers; readonly second: Papers },
  { each, patience, person }: Limits & { readonly person: number },
  { say }: Told,
): Promise<'the folder' | 'one file' | 'nothing' | Outcome> {
  const running = desk.start(program, first, []),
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
      return 'nothing'
    }
    await desk.pause(500)
  }
  const next = await capture(desk, { program, papers: second, asked: [], limit: each, patience })
  return next.kind === 'saved' ? 'the folder' : next.kind === 'access' ? 'one file' : next
}
