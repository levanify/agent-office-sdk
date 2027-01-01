import { giving, isRefusal, type Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { Schema } from 'effect'
import type { Turns } from '../long-runs/turns.ts'
import { eitherSide, openFiles, settles, textsOf, type Files } from './changed-in-office.ts'
import { linkedFiles, shows, type LinkedFiles } from './linked-number-files.ts'
import { at, letter, moving, pick, shifting, sorting, type Edit, type Table } from './linked-number-steps.ts'
import { agentOf, idIn, listIn, numberIn, type Caller } from './test-office.ts'

type Values = readonly (readonly unknown[])[]
interface Seen {
  readonly label: string
  readonly shown: string
  readonly state: string
}
interface Step {
  readonly says: string
  readonly goes: () => Promise<Reply | Refusal>
}
export interface LinkedRun {
  readonly wrong: string | undefined
  readonly counts: Readonly<Record<string, number>>
}

const Cell = giving({ value: Schema.optional(Schema.Unknown), error: Schema.optional(Schema.String) })
const Traced = giving({ place: Schema.String, state: Schema.String })
const sheets = ['Sheet1', 'Other'],
  missing: ReadonlySet<string> = new Set(['[number missing]', '#REF!'])
const plain = (value: unknown): string =>
  typeof value === 'number' ? String(Math.round(value * 10) / 10) : String(value)

class Chain {
  readonly #files: Files
  readonly #people: readonly Caller[]
  readonly #ids: LinkedFiles
  readonly #turns: Turns
  readonly #ever = new Map<string, ReadonlySet<string>>()
  readonly #done: { readonly who: Caller; readonly change: string }[] = []
  readonly #counts = new Map<string, number>()
  #number = 1000
  #now: ReadonlyMap<string, readonly string[]> = new Map()
  #sheets = 1
  private constructor(files: Files, people: readonly Caller[], ids: Chain['ids'], turns: Turns) {
    this.#files = files
    this.#people = people
    this.#ids = ids
    this.#turns = turns
  }
  get ids(): LinkedFiles {
    return this.#ids
  }
  static async begin(files: Files, turns: Turns): Promise<Chain> {
    const { boss, mia } = files,
      ids = await linkedFiles(files)
    const chain = new Chain(files, [boss, mia, await agentOf(boss)], ids, turns)
    await chain.#look()
    return chain
  }
  get counts(): Readonly<Record<string, number>> {
    return Object.fromEntries(this.#counts)
  }
  #below(most: number): number {
    return Math.floor(this.#turns.next() * most)
  }
  #counted(what: string, by = 1): void {
    this.#counts.set(what, (this.#counts.get(what) ?? 0) + by)
  }
  async #cellsOn(sheet: string): Promise<Values> {
    const said = await this.#files.boss.send('fetch', {
      id: this.#ids.model,
      what: 'content',
      place: `${sheet}!A1:Z60`,
    })
    return isRefusal(said)
      ? []
      : listIn(said, 'cells', Schema.Array(Cell)).map((row) => row.map((c) => c.value ?? null))
  }
  async #table(): Promise<Table | undefined> {
    const found: Table[] = [],
      truth = new Map<string, readonly string[]>()
    for (const sheet of sheets) {
      const cells: Values = await this.#cellsOn(sheet),
        heads = cells.flatMap((row, r) =>
          row.flatMap((value, c) =>
            value === 'Item' && row.includes('First') && row.includes('Second') ? [{ r, names: c }] : [],
          ),
        )
      for (const { r, names } of heads) {
        const c = cells[r]?.indexOf('First') ?? -1,
          second = cells[r]?.indexOf('Second') ?? -1,
          rows = cells.flatMap((row, i) => {
            const label = row[names]
            return i > r && typeof label === 'string' && label.startsWith('Item ')
              ? [{ item: label.slice(5), row: i }]
              : []
          })
        found.push({ sheet, names, column: c, second, head: r, rows })
        for (const { item, row } of rows)
          for (const [name, column] of [
            ['First', c],
            ['Second', second],
          ] as const) {
            const value = cells[row]?.[column]
            if (typeof value === 'number') {
              const label = `Item ${item} ${name}`
              truth.set(label, [...(truth.get(label) ?? []), plain(value)])
            }
          }
      }
    }
    this.#now = truth
    return found.toSorted((a, b) => b.rows.length - a.rows.length)[0]
  }
  async #look(): Promise<Table | undefined> {
    const table = await this.#table()
    for (const [label, values] of this.#now)
      this.#ever.set(label, new Set([...(this.#ever.get(label) ?? []), ...values]))
    return table
  }
  async #shown(): Promise<readonly Seen[]> {
    const { boss } = this.#files,
      { deck, memo, second } = this.#ids,
      all: Seen[] = []
    for (const [id, labels, place] of [
      [deck, shows.deck, (i: number) => `Slide 1/Title 1/link ${i + 1}`],
      [memo, shows.memo, (i: number) => `paragraph ${i + 1}/link 1`],
      [second, shows.second, (i: number) => `Sheet1!B${i + 1}`],
    ] as const) {
      const states = new Map(
        listIn(await boss.do('fetch', { id, what: 'trace', only: 'linked' }), 'sources', Traced).map((s) => [
          s.place,
          s.state,
        ]),
      )
      const said =
        id === second
          ? new Map(
              listIn(await boss.read(id, { place: 'Sheet1!A1:B6' }), 'cells', Schema.Array(Cell)).map(
                ([label, cell]) => [String(label?.value), cell?.error ?? plain(cell?.value)],
              ),
            )
          : new Map(
              [...(await textsOf(boss, id)).join(' ').matchAll(/(Item \w \w+): ([^;]*);/g)].map(
                ([, label = '', value = '']) => [label, value],
              ),
            )
      labels.forEach((label, i) => {
        all.push({
          label,
          shown: said.get(label) ?? 'nothing',
          state: states.get(place(i)) ?? `no link at ${place(i)} but at ${[...states.keys()].join(', ')}`,
        })
      })
    }
    return all
  }
  #wrongIn(seen: readonly Seen[], isUpdated: boolean): string | undefined {
    for (const { label, shown, state } of seen) {
      const now = this.#now.get(label),
        says = `${label} shows ${shown} and is called ${state}, and the model says ${now?.join(' and ') ?? 'nothing'}`
      if (missing.has(shown) !== (state === 'gone')) return `${says}. Missing and gone are not the same`
      if (!['current', 'changed', 'gone'].includes(state)) return says
      if (state === 'gone') {
        this.#counted(now === undefined ? 'gone' : 'gone, though its label has a number')
        continue
      }
      if (this.#ever.get(label)?.has(shown) !== true) return `${says}. That number never stood beside its label`
      if (state === 'current' && now?.includes(shown) !== true)
        return `${says}. It is called current, in ${JSON.stringify([...this.#now])}`
      if (isUpdated) this.#counted(state === 'current' ? 'right after an update' : 'left for a person after an update')
    }
    return undefined
  }
  #typed(table: Table): Step {
    const { sheet, names, column } = table,
      one = table.rows[this.#below(table.rows.length)],
      value = ++this.#number
    const how = this.#below(4),
      goes = (edits: readonly Edit[]) => (who: Caller) => who.tryEdit(this.#ids.model, edits)
    if (one === undefined)
      return this.#by('types nothing', goes([{ edit: 'setCells', at: 'Other!Z50', values: [[value]] }]))
    const cell = at({ sheet, row: one.row, column }),
      next = at({ sheet, row: one.row + 1, column })
    if (how === 0)
      return this.#by(
        `fills ${cell} down`,
        goes([{ edit: 'fillCells', range: `${cell}:${next.split('!')[1] ?? ''}`, direction: 'down' }]),
      )
    if (how === 1) {
      const other = table.rows[this.#below(table.rows.length)] ?? one,
        line = (item: string, row: number): Edit => ({
          edit: 'setCells',
          at: at({ sheet, row, column: names }),
          values: [[`Item ${item}`, ...Array.from({ length: column - names - 1 }, () => null), ++this.#number]],
        })
      return this.#by(
        `types ${one.item} and ${other.item} in each other's rows`,
        goes(one === other ? [line(one.item, one.row)] : [line(other.item, one.row), line(one.item, other.row)]),
      )
    }
    return this.#by(`types ${value} into ${cell}`, goes([{ edit: 'setCells', at: cell, values: [[value]] }]))
  }
  #edits(change: typeof sorting, table: Table): Step {
    const { says, edits } = change(table, (most) => this.#below(most))
    return this.#by(says, (who) => who.tryEdit(this.#ids.model, edits))
  }
  #by(says: string, goes: (who: Caller) => Promise<Reply | Refusal>): Step {
    const n = this.#below(this.#people.length),
      who = this.#people[n] ?? this.#files.boss
    return {
      says: `${['Boss', 'Mia', 'The agent'][n] ?? ''} ${says}`,
      goes: async () => {
        const done = await goes(who)
        if (!isRefusal(done) && typeof done['change'] === 'string') this.#done.push({ who, change: done['change'] })
        return done
      },
    }
  }
  #back(): Step | undefined {
    const last = this.#done[this.#done.length - 1 - this.#below(Math.min(4, this.#done.length))]
    return last === undefined
      ? undefined
      : {
          says: `Undo of ${last.change}`,
          goes: async () => {
            const done = await last.who.send('undo', { of: [last.change], changeId: last.who.changeId() })
            if (!isRefusal(done) && typeof done['change'] === 'string')
              this.#done.push({ who: last.who, change: done['change'] })
            return done
          },
        }
  }
  #older(): Step {
    const { boss } = this.#files,
      { model } = this.#ids,
      back = 1 + this.#below(4)
    return {
      says: `Back to the version ${back} changes ago`,
      goes: async () => {
        const now = numberIn(await boss.read(model))
        return boss.send('restore', {
          id: model,
          revision: Math.max(1, now - back),
          baseRevision: now,
          changeId: boss.changeId(),
        })
      },
    }
  }
  #drafted(table: Table): Step {
    const { boss } = this.#files,
      { model } = this.#ids,
      inDraft = this.#edits(sorting, table),
      line = table.rows[this.#below(table.rows.length)],
      value = ++this.#number,
      range = `${at({ ...table, row: table.head + 1, column: table.names })}:${letter(Math.max(table.column, table.second))}${(table.rows.at(-1)?.row ?? 1) + 1}`
    return {
      says: `A draft sorts ${range}, meanwhile ${value} is typed, and the draft is merged (${inDraft.says} is left out)`,
      goes: async () => {
        const made = await boss.tryEdit(
          model,
          [{ edit: 'sort', range, by: [{ column: letter(table.column), descending: true }], headings: false }],
          { draft: 'new' },
        )
        if (isRefusal(made)) return made
        if (line !== undefined)
          await boss.tryEdit(model, [{ edit: 'setCells', at: at({ ...table, row: line.row }), values: [[value]] }])
        await this.#look()
        return settles(
          boss,
          model,
          idIn(made, 'draft'),
          eitherSide(pick((most) => this.#below(most), ['main', 'draft'])),
        )
      },
    }
  }
  #copied({ sheet }: Table): Step {
    return this.#by(`copies ${sheet}`, (who) =>
      who.tryEdit(this.#ids.model, [{ edit: 'copySheet', sheet, name: `Copy ${this.#sheets++}` }]),
    )
  }
  #next(table: Table): Step {
    const dice = this.#below(100)
    return dice < 22
      ? this.#typed(table)
      : dice < 42
        ? this.#edits(sorting, table)
        : dice < 58
          ? this.#edits(shifting, table)
          : dice < 74
            ? this.#edits(moving, table)
            : dice < 88
              ? (this.#back() ?? this.#typed(table))
              : dice < 92
                ? this.#older()
                : dice < 97
                  ? this.#drafted(table)
                  : this.#copied(table)
  }
  async #updates(): Promise<void> {
    const who = this.#people[this.#below(this.#people.length)] ?? this.#files.boss
    for (const id of [this.#ids.deck, this.#ids.memo, this.#ids.second]) {
      const done = await who.tryEdit(id, [{ edit: 'updateLinks', links: 'all' }])
      this.#counted(isRefusal(done) ? 'updates refused' : 'updates')
      if (isRefusal(done)) this.#turns.say(`An update was refused: ${done.refused}: ${done.message}`)
    }
  }
  async play(length: number): Promise<string | undefined> {
    for (const _ of this.#turns.steps(length)) {
      const table = await this.#look()
      if (table === undefined || table.rows.length === 0) {
        const back = this.#older()
        this.#turns.say(back.says)
        await back.goes()
        continue
      }
      const steps = this.#below(6) === 0 ? [this.#next(table), this.#typed(table)] : [this.#next(table)],
        done = await Promise.all(steps.map((s) => s.goes()))
      done.forEach((reply, i) => {
        this.#counted(isRefusal(reply) ? 'steps refused' : 'steps')
        this.#turns.say(`${steps[i]?.says ?? ''}${isRefusal(reply) ? `: ${reply.message}` : ''}`)
      })
      const said = done.find((reply) => isRefusal(reply) && reply.message.includes('is not known in'))
      if (said !== undefined) return `A step is not written as the edit wants it: ${JSON.stringify(said)}`
      await this.#look()
      const before = this.#wrongIn(await this.#shown(), false)
      if (before !== undefined) return `Before an update: ${before}`
      if (this.#below(2) === 0) continue
      await this.#updates()
      this.#turns.say('All three files bring their linked numbers up to date')
      const after = this.#wrongIn(await this.#shown(), true)
      if (after !== undefined) return `After an update: ${after}`
    }
    return undefined
  }
}
export class LinkedNumberChains {
  readonly #files: Files
  private constructor(files: Files) {
    this.#files = files
  }
  static async start(): Promise<LinkedNumberChains> {
    return new LinkedNumberChains(await openFiles())
  }
  async run(turns: Turns, length: number): Promise<LinkedRun> {
    const chain = await Chain.begin(this.#files, turns),
      wrong = await chain.play(length)
    return { wrong, counts: chain.counts }
  }
  close(): Promise<void> {
    return this.#files.close()
  }
}
