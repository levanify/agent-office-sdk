import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { fileWorkers, joinedTypes, type Office } from '@office/server'
import { company, idIn, joins, makePlace, numberIn, openOffice, type Caller, type Company, type Place } from '../server/test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url), rows = 250, columns = 40, sheets = 10
const block = (sheet: number): readonly (readonly (string | number)[])[] => Array.from({ length: rows }, (_, r) => Array.from({ length: columns }, (__, c) => (r > 0 && c % 4 === 3 ? `=${String.fromCharCode(65 + (c - 1) % 26)}${r}+${sheet}` : r * columns + c + sheet / 7)))
describe('how long others wait while a large file is worked on', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 }), report = (error: unknown): void => { process.stderr.write(`${String(error)}\n`) }
    await first.close()
    office = openOffice(place, { origin: `http://127.0.0.1:${port}`, report, types: await joinedTypes(fontFolder), workshop: fileWorkers(fontFolder, report) })
    await office.listen({ port })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  it('E09 confirms the edits of others within 50 ms while 100,000 cells are uploaded, read, drawn and downloaded', async () => {
    const { boss } = acme, seed = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Seed', in: acme.shared })), small = idIn(await ben.do('create', { type: 'spreadsheet', title: 'Small', in: acme.shared }))
    for (let n = 1; n <= sheets; n++) await boss.edit(seed, [...(n === 1 ? [] : [{ edit: 'addSheet', name: `Sheet${n}` }]), { edit: 'setCells', at: `Sheet${n}!A1`, values: block(n) }])
    const bytes = new Uint8Array(await (await fetch(idIn(await boss.do('download', { id: seed, format: 'office' }), 'url'))).arrayBuffer()), look = await ben.read(small), state = { seen: idIn(look, 'seen'), revision: numberIn(look), busy: true }, took: number[] = []
    const editing = (async () => {
      while (state.busy) {
        const from = performance.now(), reply = await ben.do('edit', { id: small, request: idIn(look, 'request'), seen: [state.seen], baseRevision: state.revision, edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[took.length]] }] })
        took.push(performance.now() - from)
        state.seen = idIn(reply, 'seen')
        state.revision = numberIn(reply)
      }
    })()
    const sent = await boss.do('upload', { name: 'Large.xlsx', size: bytes.length })
    await fetch(idIn(sent, 'url'), { method: 'PUT', body: bytes, headers: { 'content-type': 'application/octet-stream' } })
    const large = idIn(await boss.do('create', { type: 'spreadsheet', title: 'Large', from: idIn(sent, 'uploadId'), in: acme.shared }))
    for (const what of ['outline', 'content', 'picture']) await boss.do('fetch', { id: large, what })
    for (const format of ['office', 'png']) await boss.do('download', { id: large, format })
    state.busy = false
    await editing
    const sorted = [...took].sort((a, b) => a - b), slow = sorted[Math.floor(sorted.length * 0.95)] ?? Number.NaN
    process.stdout.write(`${took.length} edits beside a file of ${bytes.length} bytes: half under ${(sorted[Math.floor(sorted.length / 2)] ?? 0).toFixed(1)} ms, 95 of 100 under ${slow.toFixed(1)} ms, all under ${(sorted.at(-1) ?? 0).toFixed(1)} ms\n`)
    expect(took.length).toBeGreaterThan(20)
    expect(slow).toBeLessThan(50)
  }, 120_000)
})
