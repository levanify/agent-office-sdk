import { refuse, type Refusal } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { sharing } from '../store/together/sharing.ts'
import type { Opened, Work } from './keeper.ts'

export interface Crossing { readonly name: string; readonly detail: string }
const listed = (names: readonly string[]): string => (names.length > 8 ? `${names.slice(0, 8).join(', ')} and ${names.length - 8} more` : names.join(', '))

export async function unconfirmed(work: Work, opened: Opened, before: ReadonlyMap<string, string | undefined> | undefined, people?: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const found = (await work.tx.all(sharing.unreadableSources, { artifact: opened.row.id })).filter((l) => (before === undefined || before.has(l.link_id)) && (people === undefined || people.has(l.person_id)))
  const shown = new Map(opened.held.file.links().map((l) => [l.id, l])), by = new Map<string, { readonly source: string; readonly names: readonly string[] }>()
  for (const l of found) {
    by.set(l.link_id, { source: l.source_id, names: [...(by.get(l.link_id)?.names ?? []), l.name] })
  }
  const out: Crossing[] = []
  for (const [id, { source, names }] of by) {
    const its = await work.tx.one(artifact.one, { id: source })
    if (its === undefined || its.role === null) return refuse('not_allowed', 'This shows a number from a file that you cannot open. Somebody who can open it has to do this')
    if (its.restricted && its.role < 4) return refuse('not_allowed', `"${its.title}" is restricted to some people. Only its owner can show numbers from it to others`)
    const link = shown.get(id), was = before?.get(id)
    out.push({ name: link === undefined ? 'A number' : `${link.shownAt}: ${was === undefined || was === link.shown ? '' : `${was} becomes `}${link.shown}`, detail: `From ${link?.address ?? 'a place'} in "${its.title}". ${listed(names)} cannot open that file, and will see this number` })
  }
  return out
}
export async function partsFromElsewhere(work: Work, opened: Opened, among: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const out: Crossing[] = []
  for (const part of opened.held.file.guarded()) {
    if (part.from === undefined || part.from === opened.row.id) continue
    const people = await work.tx.all(sharing.cannotRead, { artifact: opened.row.id, source: part.from, role: part.role === 'editor' ? 3 : 2 }).then((all) => all.filter((p) => among.has(p.id)))
    if (people.length === 0) continue
    const its = await work.tx.one(artifact.one, { id: part.from })
    if (its?.role !== 4) return refuse('not_allowed', `The ${part.what} at ${part.place} was first written in another file. Only an owner of that file can show it to ${listed(people.map((p) => p.name))}. Take it out first`)
    out.push({ name: `The ${part.what} at ${part.place}`, detail: `First written in "${its.title}". ${listed(people.map((p) => p.name))} will see it` })
  }
  return out
}
