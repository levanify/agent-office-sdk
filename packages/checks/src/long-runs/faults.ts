import { isRefusal, refuse } from '@office/core'
import type { Office } from '@office/server'
import { breakingWire, type BreakingWire } from '../server/breaking-wire.ts'
import { agentOf, company, joins, makePlace, openOffice, type Caller, type Company, type Place } from '../server/test-office.ts'
import type { LongRun, Ran } from './frame.ts'
import type { Turns } from './turns.ts'

interface Server { readonly name: string; readonly office: Office; readonly wire: BreakingWire }
interface Line { readonly text: string; readonly change: string }
const quiet = { report: () => undefined }, most = 400
class Servers {
  readonly #place: Place
  readonly #turns: Turns
  readonly #all: Server[] = []
  #made = 0
  constructor(place: Place, turns: Turns) { this.#place = place; this.#turns = turns }
  async start(): Promise<void> {
    const name = `server ${this.#turns.seed}-${this.#made++}`, wire = await breakingWire(this.#place.database.owner, Math.floor(this.#turns.next() * 1e9), 80)
    this.#all.push({ name, wire, office: openOffice({ ...this.#place, database: { ...this.#place.database, owner: wire.owner } }, { ...quiet, server: name }) })
  }
  any(): Server { const its = this.#all[Math.floor(this.#turns.next() * this.#all.length)]; if (its === undefined) throw new Error('No server runs'); return its }
  async stop(one: Server): Promise<void> {
    this.#all.splice(this.#all.indexOf(one), 1)
    await one.wire.close()
    await one.office.close().catch(() => undefined)
  }
  get breaks(): number { return this.#all.reduce((sum, { wire }) => sum + wire.breaks(), 0) }
  async close(): Promise<void> { for (const one of [...this.#all]) { one.wire.mend(); await one.office.close().catch(() => undefined); await one.wire.close() } }
}
async function untilDone(say: () => Promise<Awaited<ReturnType<Caller['send']>>>, what: string): Promise<Readonly<Record<string, unknown>>> {
  let last = ''
  for (let tries = 0; tries < most; tries++) {
    const reply = await say().catch((error: unknown) => refuse('again', String(error)))
    if (!isRefusal(reply)) return reply
    last = `${reply.refused}: ${reply.message}`
  }
  throw new Error(`${what} never worked\n${last}`)
}
async function play(turns: Turns, length: number, place: Place, acme: Company, people: readonly Caller[]): Promise<Ran> {
  const servers = new Servers(place, turns), id = await acme.boss.note(`Chain ${turns.seed}`, [], acme.shared), lines: Line[] = [], counts = { edits: 0, undone: 0, repeated: 0, stopped: 0, breaks: 0 }
  const free = () => place.database.ask('update artifact set server_until = null where id = $1', [id]), one = (): Caller => people[Math.floor(turns.next() * people.length)] ?? acme.boss
  await free()
  for (let n = 0; n < 2; n++) await servers.start()
  const adds = async (text: string): Promise<void> => {
    const who = one(), changeId = who.changeId(), again = turns.next() < 0.3, done = await untilDone(async () => { await free(); return who.on(servers.any().office).tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text } }], { changeId }) }, `The edit ${text}`)
    lines.push({ text, change: String(done['change']) })
    counts.edits++
    if (!again) return
    const second = await untilDone(async () => { await free(); return who.on(servers.any().office).tryEdit(id, [{ edit: 'insertLine', after: 'start', line: { text } }], { changeId }) }, `The repeated edit ${text}`)
    counts.repeated++
    if (second['change'] !== done['change']) throw new Error(`The same edit became two changes\n${text}`)
  }
  for (const step of turns.steps(length)) {
    const kind = turns.next()
    if (kind < 0.55) { turns.say(`${step}: an edit`); await adds(`line ${step}`) } else if (kind < 0.75) { turns.say(`${step}: three edits at once`); await Promise.all([0, 1, 2].map((n) => adds(`line ${step}/${n}`))) } else if (kind < 0.9) {
      const [line] = lines.splice(Math.floor(turns.next() * lines.length), 1)
      if (line === undefined) continue
      const { boss } = acme, changeId = boss.changeId()
      turns.say(`${step}: ${line.text} is taken back`)
      await untilDone(async () => { await free(); return boss.on(servers.any().office).send('undo', { of: [line.change], changeId }) }, `Taking back ${line.text}`)
      counts.undone++
    } else { turns.say(`${step}: a server is gone`); counts.breaks += servers.breaks; await servers.start(); await servers.stop(servers.any()); counts.stopped++ }
  }
  counts.breaks += servers.breaks
  await servers.close()
  await free()
  const fresh = openOffice(place, { ...quiet, server: `fresh ${turns.seed}` }), boss = acme.boss.on(fresh)
  try {
    const there = [...await boss.lines(id)].sort(), due = lines.map((l) => l.text).sort(), revisions = (await place.database.ask("select revision::int as r from change where artifact_id = $1 and branch = 'main' order by revision", [id])).map((r) => Number(r['r']))
    if (JSON.stringify(there) !== JSON.stringify(due)) return { wrong: `What was confirmed is not what is there\nmissing: ${due.filter((d) => !there.includes(d)).join(', ')}\ntoo much: ${there.filter((t, n) => !due.includes(t) || there.indexOf(t) !== n).join(', ')}`, counts }
    if (revisions.some((r, n) => r !== n + 1)) return { wrong: `The revisions have a gap\n${revisions.join(' ')}`, counts }
    return { wrong: undefined, counts }
  } finally { await fresh.close() }
}
export const faults: LongRun = {
  proves: 'E06', says: 'Several people and an agent write through servers that lose their database at any moment or stop, and everything that was confirmed is there once', length: 40,
  opens: async () => {
    const place = await makePlace(), office = openOffice(place, quiet), acme = await company(office, 'acme'), ann = await joins(office, acme, 'ann', 'editor'), agent = await agentOf(ann), people = [acme.boss, ann, agent]
    return { play: (turns, { length }) => play(turns, length, place, acme, people), close: async () => { await office.close(); await place.drop() } }
  },
}
