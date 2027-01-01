import { giving, isRefusal, refuse } from '@office/core'
import { joinedTypes, type Office } from '@office/server'
import { Schema } from 'effect'
import type { Turns } from '../long-runs/turns.ts'
import { stopsAfter, type Part } from './breaking-wire.ts'
import { cellsIn, clashesIn, eitherSide, merges, sheetWith, textsOf } from './changed-in-office.ts'
import {
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const set = (at: string, value: string | number) => ({ edit: 'setCells', at: `Sheet1!${at}`, values: [[value]] })
const others = {
  nothing: ['model', []],
  'the same input': ['model', [set('B2', 11)]],
  'another input': ['model', [set('B3', 5)]],
  'the unit': ['model', [set('B1', 'Cost in thousands')]],
  'a row above the total': ['model', [{ edit: 'insertRows', before: 'Sheet1!3', values: [['Food', 7]] }]],
  'another slide': ['deck', [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Budget' }]],
  'the title': ['deck', [{ edit: 'setText', at: 'Slide 1/Title 1', text: 'Costs were X' }]],
} as const
export type Other = keyof typeof others
export const allOthers = [
  'nothing',
  'the same input',
  'another input',
  'the unit',
  'a row above the total',
  'another slide',
  'the title',
] as const satisfies readonly Other[]
export interface Stopped {
  readonly wrong: string | undefined
  readonly wentThrough: boolean
  readonly left: 'old' | 'new'
  readonly messages: number
}

const Traced = giving({ state: Schema.optional(Schema.String) })
export class MergeStops {
  readonly #place: Place
  readonly #office: Office
  readonly #types: Awaited<ReturnType<typeof joinedTypes>>
  readonly #acme: Company
  readonly #mia: Caller
  #turn = 0
  #most: number | undefined
  private constructor(
    place: Place,
    office: Office,
    types: Awaited<ReturnType<typeof joinedTypes>>,
    acme: Company,
    mia: Caller,
  ) {
    this.#place = place
    this.#office = office
    this.#types = types
    this.#acme = acme
    this.#mia = mia
  }
  static async start(): Promise<MergeStops> {
    const place = await makePlace(),
      types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
      office = openOffice(place, { types }),
      acme = await company(office, 'acme')
    return new MergeStops(place, office, types, acme, await joins(office, acme, 'mia', 'editor'))
  }
  async close(): Promise<void> {
    await this.#office.close()
    await this.#place.drop()
  }
  async #frees(ids: readonly string[]): Promise<void> {
    await this.#place.database.ask('update artifact set server_until = null where id = any($1)', [ids])
  }
  async stops(
    sent: number,
    between: Other = 'nothing',
    before: Other = 'nothing',
    last: Part = 'is cut',
  ): Promise<Stopped> {
    const { boss, shared } = this.#acme,
      title = `Stopped ${++this.#turn}`,
      model = await sheetWith(
        boss,
        `${title}, model`,
        [
          ['Price', 'Cost'],
          ['Rent', 10],
          ['Travel', 0],
          ['Costs', '=SUM(B2:B3)'],
        ],
        shared,
      ),
      deck = idIn(await boss.do('create', { type: 'deck', title: `${title}, deck`, in: shared })),
      ids = [model, deck]
    await boss.edit(deck, [{ edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Costs are X' }])
    const draft = idIn(await boss.edit(model, [set('B2', 12)], { draft: 'new' }), 'draft')
    await boss.edit(
      deck,
      [{ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'X' }, artifact: model, address: 'Sheet1!B4' }],
      { draft, baseRevision: 0 },
    )
    const meanwhile = async (what: Other, who: Caller): Promise<void> => {
      const [file, edits] = others[what]
      if (edits.length > 0) await who.tryEdit(file === 'model' ? model : deck, edits)
    }
    const revisions = async (who: Caller): Promise<readonly number[]> =>
      Promise.all(ids.map(async (id) => numberIn(await who.do('fetch', { id, what: 'outline' }))))
    const stands = async (
      who: Caller,
    ): Promise<{ readonly shown: string; readonly rent: unknown; readonly total: unknown }> => {
      const rows = await cellsIn(who, model, 'Sheet1!A1:B9'),
        of = (name: string): unknown => rows.find(([n]) => n === name)?.[1]
      return { shown: (await textsOf(who, deck))[0] ?? '', rent: of('Rent'), total: of('Costs') }
    }
    const saysOld = async (who: Caller): Promise<boolean> =>
      listIn(await who.do('fetch', { id: deck, what: 'trace' }), 'sources', Traced).some(
        ({ state }) => state !== 'current',
      )
    await meanwhile(before, this.#mia)
    const was = await stands(boss),
      [first, second] = await revisions(boss),
      wire = await stopsAfter(this.#place.database.owner, sent, last),
      quiet = { types: this.#types, report: () => undefined }
    const stopping = openOffice(
        { ...this.#place, database: { ...this.#place.database, owner: wire.owner } },
        { ...quiet, server: `stops ${this.#turn}` },
      ),
      call = { id: deck, draft, baseRevision: second ?? 0, changeId: boss.changeId() }
    await this.#frees(ids)
    const reply = await boss
        .on(stopping)
        .send('merge', call)
        .catch((error: unknown) => refuse('again', String(error))),
      wentThrough = wire.breaks() === 0,
      messages = wire.sent(),
      says = `stopped after ${sent} messages (the next one ${last}), ${before} before and ${between} in between`
    wire.mend()
    await stopping.close()
    await wire.close()
    await this.#frees(ids)
    const next = openOffice(this.#place, { ...quiet, server: `next ${this.#turn}` }),
      who = boss.on(next)
    const wrong = (why: string): Stopped => ({ wrong: `${says}: ${why}`, wentThrough, left: 'old', messages })
    try {
      const left = await stands(who),
        [a = 0, b = 0] = await revisions(who),
        grown = [a - (first ?? 0), b - (second ?? 0)],
        isOld = JSON.stringify(left) === JSON.stringify(was)
      if (isOld ? grown.some((n) => n !== 0) : grown.some((n) => n !== 1))
        return wrong(`The files stand at ${JSON.stringify(left)}, and their versions grew by ${grown.join(' and ')}`)
      if (!isOld && (left.rent !== 12 || (!left.shown.endsWith(String(left.total)) && !(await saysOld(who)))))
        return wrong(`Half of the draft went in: ${JSON.stringify(left)}`)
      if (!isRefusal(reply) && reply['status'] === 'merged' && isOld)
        return wrong('It was confirmed, and it is not there')
      await meanwhile(between, this.#mia.on(next))
      const again = await who.send('merge', call),
        done = isRefusal(again) || again['status'] === 'needs_review' ? undefined : again
      if (done === undefined) {
        if (!isOld) return wrong(`It went in, and the same call again says ${JSON.stringify(again).slice(0, 300)}`)
        for (let turn = 0; turn < 8; turn++) {
          const asked = good(await merges(who, deck, draft))
          if (asked['status'] !== 'needs_review') break
          for (const id of ids) {
            const open = (await clashesIn(who, id, draft)).filter((c) => c.choice === undefined)
            if (open.length > 0)
              await who.do('decide', {
                id: draft,
                decisions: open.map((c) => ({ item: c.item, choice: eitherSide('draft')(c) })),
              })
          }
          if (turn === 7) return wrong('The review does not end')
        }
      }
      const ended = await stands(who),
        [, end = 0] = await revisions(who),
        twice = await who.send('merge', call)
      if (ended.rent !== 12 && !(between === 'the same input' && !isOld))
        return wrong(`The change of the draft is not there: ${JSON.stringify(ended)}`)
      if (
        !(between === 'the title' && !isOld) &&
        !ended.shown.endsWith(String(ended.total)) &&
        isOld &&
        !(await saysOld(who))
      )
        return wrong(
          `The deck shows another number than the model, and does not say that it is an old one: ${JSON.stringify(ended)}`,
        )
      if ((await revisions(who))[1] !== end)
        return wrong(`The same call once more changed the deck again: ${JSON.stringify(twice).slice(0, 200)}`)
      return { wrong: undefined, wentThrough, left: isOld ? 'old' : 'new', messages }
    } finally {
      await next.close()
    }
  }
  async run(
    turns: Turns,
    length: number,
  ): Promise<{ readonly wrong: string | undefined; readonly counts: Readonly<Record<string, number>> }> {
    const counts = { old: 0, new: 0, whole: 0 },
      of = (): Other => allOthers[Math.floor(turns.next() * allOthers.length)] ?? 'nothing'
    for (const _ of turns.steps(length)) {
      this.#most ??= (await this.stops(Number.MAX_SAFE_INTEGER)).messages
      const most = this.#most,
        nearTheEnd = turns.next() < 0.5,
        sent = nearTheEnd ? most - Math.floor(turns.next() * 8) : Math.floor(turns.next() * most),
        between = of(),
        before = turns.next() < 0.5 ? 'nothing' : of(),
        last = turns.next() < 0.5 ? 'is cut' : 'goes, and nothing comes back'
      turns.say(
        `stops after ${sent} of ${most} messages (the next one ${last}), ${before} before, ${between} in between`,
      )
      const { wrong, wentThrough, left } = await this.stops(sent, between, before, last)
      counts[left]++
      if (wentThrough) counts.whole++
      if (wrong !== undefined) return { wrong, counts }
    }
    return { wrong: undefined, counts }
  }
}
