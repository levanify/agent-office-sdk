import { expect, it } from 'vitest'
import { sheetWith } from '../server/changed-in-office.ts'
import { idIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { cellsOf, saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const guest = `
import {OfficeProvider,OfficeWorkspace} from '@office/react'

const consent=async(scope)=>{
  document.documentElement.dataset.consent=scope.kind
  const mode=localStorage.getItem('fixture')
  if(mode==='decline')return undefined
  const data=new Uint8Array(32).fill(mode==='other'?89:67)
  return crypto.subtle.importKey('raw',data,'AES-GCM',false,['encrypt','decrypt'])
}
export function OurApp({server}){
  return <OfficeProvider server={server} recoverEdits={consent}><OfficeWorkspace boardFrames ownApp /></OfficeProvider>
}
`
it('E05 recovers an encrypted pending workbook value only after host consent and authentication [cap:SH-67]', async () => {
  const site = await Site.open({ appFolder: await builtPage('app', guest) })
  try {
    const { boss, shared } = await site.found()
    const id = await sheetWith(boss, 'Offline costs', [[10, 20]], shared)
    const url = site.address + '/files/' + id
    const { page, context } = await site.as(boss, '/files/' + id)
    await page.getByRole('grid').waitFor()
    await saved(page)
    expect(await page.locator('html').getAttribute('data-consent')).toBe('spreadsheet')
    await context.setOffline(true)
    await toCell(page, 'A1')
    await page.keyboard.type('Local wording')
    await page.keyboard.press('Enter')
    await page.getByText('Offline', { exact: true }).first().waitFor()
    await page.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    await page.evaluate(() => localStorage.setItem('fixture', 'other'))
    await page.close()
    await context.setOffline(false)
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[88]] }])
    const other = await context.newPage()
    await other.goto(url)
    await other.getByRole('grid').waitFor()
    await other.getByText(/Local recovery is unavailable/).waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!A1:B1')).toEqual([[10, 88]])
    await other.evaluate(() => localStorage.setItem('fixture', 'decline'))
    await other.reload()
    await other.getByRole('grid').waitFor()
    await saved(other)
    expect(await cellsOf(boss, id, 'Sheet1!A1:B1')).toEqual([[10, 88]])
    await other.evaluate(() => localStorage.removeItem('fixture'))
    await other.reload()
    await other.getByRole('grid').waitFor()
    await until(() => cellsOf(boss, id, 'Sheet1!A1:B1'), [['Local wording', 88]])
    await saved(other)
    expect(await other.getByText('Pending changes saved on this device').count()).toBe(0)
    const revision = (await boss.read(id))['revision']
    await other.reload()
    await other.getByRole('grid').waitFor()
    await saved(other)
    expect((await boss.read(id))['revision']).toEqual(revision)
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
it('E05 restores document typing after another paragraph changed during an outage [cap:DO-63]', async () => {
  const site = await Site.open({ appFolder: await builtPage('app', guest) })
  try {
    const { boss, shared } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Memo', in: shared }))
    await boss.edit(id, [
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Start' }, { paragraph: 'End' }] },
    ])
    const { page, context } = await site.as(boss, '/files/' + id)
    const desk = page.locator('.ao-doc-desk')
    await desk.waitFor()
    await saved(page)
    expect(await page.locator('html').getAttribute('data-consent')).toBe('document')
    await desk.click({ position: { x: 300, y: 200 } })
    await page.keyboard.press('ControlOrMeta+Home')
    await context.setOffline(true)
    await page.keyboard.type('Pending ')
    await page.keyboard.press('ArrowRight')
    await page.getByText('Offline', { exact: true }).first().waitFor()
    await page.getByText('Pending changes saved on this device', { exact: true }).waitFor()
    await page.close()
    await context.setOffline(false)
    await boss.edit(id, [{ edit: 'setText', at: 'paragraph 2', text: 'Remote' }])
    const reopened = await context.newPage()
    await reopened.goto(site.address + '/files/' + id)
    await reopened.locator('.ao-doc-desk').waitFor()
    await until(
      async () => JSON.stringify(await boss.read(id, { place: 'paragraph 1' })).includes('Pending Start'),
      true,
    )
    expect(JSON.stringify(await boss.read(id, { place: 'paragraph 2' }))).toContain('Remote')
    await saved(reopened)
    await context.close()
  } finally {
    await site.close()
  }
}, 120000)
