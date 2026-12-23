import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { fileToEmbed } from '../decks/files-to-embed.ts'
import { idIn, joins } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

it('U10 D10 embeds a file, saves it byte for byte, puts a changed file back and shows a viewer only the picture [cap:SL-35] [cap:CMD-DECK-SET-OBJECT]', async () => {
  const announced = { 'edit deck addSlide': '2026-12-20', 'edit deck setObject': '2026-12-20' }
  const site = await Site.open({ announced: { announced, able: {} } })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'vera', 'viewer')
    const id = idIn(await boss.do('create', { type: 'deck', title: 'Plan', in: shared }))
    await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
    const facts = async () =>
      JSON.stringify(await boss.send('fetch', { id, what: 'object', place: 'Embedded file of Slide 1/Budget' }))
    const { page } = await site.as(boss, '/files/' + id, { width: 1440, height: 900 })
    const buffer = (bytes: Uint8Array) => ({ mimeType: 'application/octet-stream', buffer: Buffer.from(bytes) })
    await page.getByRole('button', { name: /^Format \(/ }).click({ timeout: 8000 })
    const region = page.getByRole('region', { name: 'Embedded file', exact: true })
    const first = fileToEmbed('xlsx', 'Budget 2026')
    await region.getByLabel('Embed a file', { exact: true }).setInputFiles({ name: 'Budget.xlsx', ...buffer(first) })
    await until(facts, expect.stringContaining('spreadsheet'), 12)
    const save = region.getByRole('button', { name: 'Save a copy of the file', exact: true })
    const [download] = await Promise.all([page.waitForEvent('download'), save.click({ timeout: 8000 })])
    expect(download.suggestedFilename()).toBe('Budget.xlsx')
    expect(new Uint8Array(await readFile(await download.path()))).toEqual(first)
    const second = fileToEmbed('docx', 'Dear reader')
    await region
      .getByLabel('Replace the file', { exact: true })
      .setInputFiles({ name: 'Letter.docx', ...buffer(second) })
    await until(facts, expect.stringContaining('document'), 12)
    await region.getByText(/^Word document/).waitFor({ timeout: 8000 })
    const [changed] = await Promise.all([page.waitForEvent('download'), save.click({ timeout: 8000 })])
    expect(new Uint8Array(await readFile(await changed.path()))).toEqual(second)
    await region
      .getByLabel('Replace the file', { exact: true })
      .setInputFiles({ name: 'Macro.xlsx', ...buffer(fileToEmbed('xlsx', 'Budget', true)) })
    await page
      .getByText('Choose a DOCX, XLSX or PPTX file of up to 50 MB without macros or a password')
      .waitFor({ timeout: 8000 })
    expect(await facts()).toContain('document')
    const { page: seen } = await site.as(viewer, '/files/' + id)
    await seen.getByRole('button', { name: 'Present', exact: true }).waitFor({ timeout: 8000 })
    expect(await seen.getByRole('region', { name: 'Embedded file', exact: true }).count()).toBe(0)
  } finally {
    await site.close()
  }
}, 120000)
