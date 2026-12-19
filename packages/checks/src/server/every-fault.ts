import type { RawEdit } from '@office/core'
import type { HasMargin } from '@office/draw'
import type { Fault, Planned, Way } from './faulty-door.ts'
import { LiveFile, type Played, type Servers } from './live-file.ts'

export interface SmallStory { readonly together: readonly (readonly [RawEdit, RawEdit])[]; readonly byServer: RawEdit; readonly last: RawEdit; readonly shows: (text: string) => boolean }
const faults = ['lost', 'doubled', 'cut', 'another server takes the file'] as const
interface Case { readonly person: number; readonly way: Way; readonly at: number; readonly fault: Fault | 'another server takes the file' }
interface Heard { readonly up: number; readonly down: number }

export class EveryFault<Reader extends HasMargin, Writer extends Reader> {
  readonly cases: readonly Case[]
  readonly #servers: Servers
  readonly #played: Played<Reader, Writer>
  readonly #story: SmallStory
  private constructor(servers: Servers, played: Played<Reader, Writer>, story: SmallStory, cases: readonly Case[]) { this.#servers = servers; this.#played = played; this.#story = story; this.cases = cases }
  static async count<Reader extends HasMargin, Writer extends Reader>(servers: Servers, played: Played<Reader, Writer>, story: SmallStory): Promise<EveryFault<Reader, Writer>> {
    const quiet = await new EveryFault(servers, played, story, []).#tells(undefined)
    if (quiet.wrong !== undefined) throw new Error(`Without any fault: ${quiet.wrong}`)
    return new EveryFault(servers, played, story, quiet.heard.flatMap((heard, person) => (['up', 'down'] as const).flatMap((way) => Array.from({ length: heard[way] }, (_, at) => faults.map((fault) => ({ person, way, at, fault }))).flat())))
  }
  static says({ person, way, at, fault }: Case): string { return `message ${at + 1} ${way === 'up' ? 'from' : 'to'} person ${person + 1}: ${fault}` }
  async play(one: Case): Promise<string | undefined> { const { wrong } = await this.#tells(one); return wrong === undefined ? undefined : `${EveryFault.says(one)}. ${wrong}` }
  async #tells(one: Case | undefined): Promise<{ readonly wrong: string | undefined; readonly heard: readonly Heard[] }> {
    const heard = [{ up: 0, down: 0 }, { up: 0, down: 0 }], on = { moves: (): void => undefined }
    const planned = (person: number): Planned => (way) => {
      const its = heard[person], at = its?.[way] ?? 0
      if (its !== undefined) its[way]++
      if (one?.person !== person || one.way !== way || one.at !== at) return undefined
      if (one.fault !== 'another server takes the file') return one.fault
      on.moves()
      return 'cut'
    }
    const live = await LiveFile.open(this.#servers, this.#played, { seed: 1, people: 2, planned }), [ann, ben] = live.tabs, { together, byServer, last, shows } = this.#story
    if (ann === undefined || ben === undefined) throw new Error('Two people have to be there')
    on.moves = () => { void live.moves() }
    const settled = async (): Promise<void> => { const { wrong } = await live.settles(); if (wrong !== undefined) throw new Error(wrong) }
    const edits = (by: typeof ann, edit: RawEdit): void => { const made = by.open.edit([edit], 'An edit'); if (made !== undefined) throw new Error(`Refused at once: ${made.refusal.message}`) }
    try {
      for (const [hers, his] of together) { edits(ann, hers); edits(ben, his) }
      await settled()
      void ann.open.undo()
      await this.#servers.company.boss.on(live.where).edit(live.id, [byServer])
      await settled()
      await live.moves()
      edits(ben, last)
      await settled()
      const { wrong, counts } = await live.finds(), text = this.#played.says(ann.open.view().reader)
      if (wrong !== undefined) return { wrong, heard }
      return { wrong: counts.lost > 0 ? `${counts.lost} changes were not saved, and nothing stood against them` : shows(text) ? undefined : 'An edit is missing, or the undone one is still there', heard }
    } catch (error) { return { wrong: error instanceof Error ? error.message : String(error), heard } } finally { live.close() }
  }
}
