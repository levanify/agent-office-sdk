import { join } from 'node:path'
import { startServer } from '@office/server'
import { openPdf } from '@office/pdf'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { pdfPlace } from './pdf-edits.ts'
import { sent } from './changed-in-office.ts'
import { placedPdf } from './placed-pdf.cases.ts'
import { company, emailOf, good, idIn, joins } from './test-office.ts'

it('L09 checks editing rights on all PDF inputs at issuance and consumption with production file workers [cap:PD-23] [cap:PD-24] [cap:ACTION-DOWNLOAD]', async () => {
  const { place, port } = await pdfPlace()
  const address = 'http://127.0.0.1:' + port
  const server = await startServer({
    database: { owner: place.database.owner, password: place.database.password },
    files: join(place.folder, 'files'),
    record: join(place.folder, 'record'),
    host: '127.0.0.1',
    address,
    port,
    pdfPages: true,
  })
  const { office } = server
  try {
    const team = await company(office, 'press')
    const { boss } = team
    const writer = await joins(office, team, 'writer', 'editor')
    const create = async (title: string, shared: boolean) =>
      idIn(
        await boss.do('create', {
          type: 'pdf',
          title,
          from: await sent(boss, title + '.pdf', placedPdf()),
          ...(shared ? { in: team.shared } : {}),
        }),
      )
    const id = await create('Main', true)
    const other = await create('Private', false)
    const primary = { id, format: 'pdf' }
    const combined = {
      ...primary,
      pdfJob: { action: 'pdf.combine', revision: 0, name: 'Both', files: [{ id: other, revision: 0 }] },
    }
    const split = {
      ...primary,
      pdfJob: {
        action: 'pdf.split',
        revision: 0,
        name: 'Only',
        output: 'pdf',
        partitions: [{ name: 'First', pages: ['3 0 R'] }],
      },
    }
    const allow = async (role: 'editor' | 'viewer') => {
      const result = await boss.do('share', { id: other, change: { kind: 'give', to: emailOf(team, 'writer'), role } })
      if (result['approvalUrl'] !== undefined) good(await boss.approve(result))
    }
    const link = async (input: Readonly<Record<string, unknown>>) =>
      z.string().parse((await writer.do('download', input))['url'])
    const pages = async (url: string) => {
      const response = await fetch(url)
      expect(response.ok).toBe(true)
      return good(openPdf(new Uint8Array(await response.arrayBuffer()))).count
    }
    const outline = await writer.read(id, { what: 'outline' })
    expect(outline['notes']).toContainEqual(expect.stringContaining('pdf.combine'))
    expect(outline['notes']).toContainEqual(expect.stringContaining('pdf.split'))
    const document = idIn(await boss.do('create', { type: 'document', title: 'Letter', in: team.shared }))
    expect(
      await writer.send('download', {
        ...combined,
        pdfJob: { ...combined.pdfJob, files: [{ id: document, revision: 0 }] },
      }),
    ).toHaveProperty('refused', 'invalid')
    for (const options of [
      { place: 'page 1' },
      { draft: 'd_1' },
      { revision: 0 },
      { after: '1' },
      { numbersOnly: true },
      { toRefresh: true },
      { width: 200 },
    ])
      expect(await writer.send('download', { ...split, ...options })).toHaveProperty('refused', 'invalid')
    for (const name of ['../private', 'NUL', 'page.pdf', 'part '])
      expect(await writer.send('download', { ...split, pdfJob: { ...split.pdfJob, name } })).toHaveProperty(
        'refused',
        'invalid',
      )
    expect(await writer.send('download', combined)).toHaveProperty('refused', 'not_found')
    await allow('editor')
    expect(await pages(await link(combined))).toBe(4)
    const granted = await link(combined)
    const whole = await link(primary)
    await allow('viewer')
    expect((await fetch(granted)).ok).toBe(false)
    expect(await writer.send('download', combined)).toHaveProperty('refused', 'not_allowed')
    expect(await pages(whole)).toBe(2)
    await allow('editor')
    const removed = await link(combined)
    const deletion = await boss.do('delete', { id: other })
    if (deletion['approvalUrl'] !== undefined) good(await boss.approve(deletion))
    expect((await fetch(removed)).ok).toBe(false)
    expect(await writer.send('download', combined)).toHaveProperty('refused')
    const single = await link(split)
    const down = await boss.do('share', {
      id: team.shared,
      change: { kind: 'give', to: emailOf(team, 'writer'), role: 'viewer' },
    })
    if (down['approvalUrl'] !== undefined) good(await boss.approve(down))
    expect((await fetch(single)).ok).toBe(false)
    expect(await writer.send('download', split)).toHaveProperty('refused', 'not_allowed')
    expect(await writer.send('download', primary)).toHaveProperty('refused', 'invalid')
    const page = await fetch(await link({ ...primary, place: 'page 1' }))
    expect(page.status).toBe(200)
    expect(
      Buffer.from(await page.arrayBuffer())
        .subarray(0, 5)
        .toString(),
    ).toBe('%PDF-')
  } finally {
    await office.close()
    await place.drop()
  }
}, 180_000)
