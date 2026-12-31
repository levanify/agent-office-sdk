import type { Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { fileWorkers, joinedTypes, type Office, type Reply } from '@office/server'
import { expect } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import {
  company,
  good,
  idIn,
  joins,
  listIn,
  makePlace,
  numberIn,
  openOffice,
  toldOf,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url),
  Cell = giving({ value: Schema.optional(Schema.Unknown) }),
  Text = giving({ text: Schema.String })
const Clash = giving({
  item: Schema.String,
  shownAt: Schema.optional(Schema.String),
  place: Schema.String,
  why: Schema.String,
  choices: Schema.Array(Schema.String),
  choice: Schema.optional(Schema.String),
  main: Schema.optional(Schema.Unknown),
  draft: Schema.optional(Schema.Unknown),
  merged: Schema.optional(Schema.Unknown),
})
export type Clash = typeof Clash.Type
export type Files = Awaited<ReturnType<typeof openFiles>>
export async function openFiles() {
  const place: Place = await makePlace(),
    types = await joinedTypes(fontFolder),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  const origin = `http://127.0.0.1:${port}`
  const office: Office = openOffice(place, {
    types,
    origin,
    workshop: fileWorkers(
      fontFolder,
      (error) => {
        process.stderr.write(`${toldOf(error)}\n`)
      },
      { seconds: 300, secondsToStart: 300 },
    ),
  })
  await office.listen({ port })
  const acme: Company = await company(office, 'acme'),
    mia = await joins(office, acme, 'mia', 'editor')
  return {
    place,
    office,
    origin,
    acme,
    boss: acme.boss,
    mia,
    close: async () => {
      await office.close()
      await place.drop()
    },
  }
}
export async function given(
  who: Caller,
  id: string,
  more: Readonly<Record<string, unknown>> = {},
): Promise<Uint8Array> {
  const answer = await fetch(idIn(await who.do('download', { id, format: 'office', ...more }), 'url'))
  expect(answer.status).toBe(200)
  return new Uint8Array(await answer.arrayBuffer())
}
export async function sent(who: Caller, name: string, bytes: Uint8Array): Promise<string> {
  const address = await who.do('upload', { name, size: bytes.length }),
    put = await fetch(idIn(address, 'url'), {
      method: 'PUT',
      body: new Uint8Array(bytes),
      headers: { 'content-type': 'application/octet-stream' },
    })
  expect(put.status).toBe(200)
  return idIn(address, 'uploadId')
}
const kinds = { xlsx: 'spreadsheet', pptx: 'deck', docx: 'document' } as const
export async function sendBack(
  who: Caller,
  ending: keyof typeof kinds,
  bytes: Uint8Array,
  more: Readonly<Record<string, unknown>> = {},
): Promise<Reply | Refusal> {
  return who.send('create', {
    type: kinds[ending],
    title: 'Sent back',
    from: await sent(who, `Sent back.${ending}`, bytes),
    changeId: who.changeId(),
    ...more,
  })
}
export async function importCopy(
  who: Caller,
  original: string,
  ending: keyof typeof kinds,
  bytes: Uint8Array,
  folder: string,
): Promise<string> {
  const copy = idIn(good(await sendBack(who, ending, bytes, { in: folder, asNew: true })))
  expect(copy).not.toBe(original)
  return copy
}
export function inOffice(bytes: Uint8Array, change: (text: string, path: string) => string): Uint8Array {
  const parts = OfficePackage.open(bytes)
  let changed = 0
  for (const path of parts.paths.filter((p) => /\.(xml|rels)$/.test(p))) {
    const text = parts.text(path) ?? '',
      next = change(text, path)
    if (next !== text) {
      parts.setBytes(path, new TextEncoder().encode(next))
      changed++
    }
  }
  if (changed === 0) throw new Error('Nothing in the file was changed')
  return parts.save()
}
export async function sheetWith(
  who: Caller,
  title: string,
  values: readonly (readonly unknown[])[],
  into: string,
): Promise<string> {
  const id = idIn(await who.do('create', { type: 'spreadsheet', title, in: into }))
  await who.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values }])
  return id
}
export const cellsIn = async (
  who: Caller,
  id: string,
  place: string,
  more: Readonly<Record<string, unknown>> = {},
): Promise<readonly (readonly unknown[])[]> =>
  listIn(await who.read(id, { place, ...more }), 'cells', Schema.Array(Cell)).map((row) =>
    row.map((c) => c.value ?? null),
  )
export const textsOf = async (
  who: Caller,
  id: string,
  more: Readonly<Record<string, unknown>> = {},
): Promise<readonly string[]> => listIn(await who.read(id, more), 'text', Text).map((t) => t.text)
export const clashesIn = async (who: Caller, id: string, draft: string): Promise<readonly Clash[]> =>
  listIn(await who.do('fetch', { id, what: 'draft', draft, limit: 500 }), 'clashes', Clash)
export const merges = async (who: Caller, id: string, draft: string): Promise<Reply | Refusal> =>
  who.send('merge', {
    id,
    draft,
    baseRevision: numberIn(await who.do('fetch', { id, what: 'outline' })),
    changeId: who.changeId(),
  })
export async function settles(
  who: Caller,
  id: string,
  draft: string,
  choose: (clash: Clash) => string,
): Promise<Reply> {
  for (let turn = 0; turn < 10; turn++) {
    const reply = good(await merges(who, id, draft))
    if (reply['status'] !== 'needs_review') return reply
    for (const clash of (await clashesIn(who, id, draft)).filter((c) => c.choice === undefined))
      await who.do('decide', { id: draft, decisions: [{ item: clash.item, choice: choose(clash) }] })
  }
  throw new Error('The review does not end')
}
export const eitherSide =
  (side: 'main' | 'draft') =>
  ({ choices }: Clash): string =>
    choices.includes(side) ? side : (choices[0] ?? '')
