import { ownList } from '@office/server'
import { it, expect } from 'vitest'
import { Caller, idIn } from '../server/test-office.ts'
import { builtPage } from './built-pages.ts'
import { Site } from './site.ts'

const chatPage = await builtPage('chat')
it('U03 opens a selected Board from a chat result and undoes only its label change [cap:CHAT-EDIT]', async () => {
  const list = await ownList()
  const site = await Site.open({
    boardFrames: true,
    announced: {
      ...list,
      announced: { ...list.announced, 'edit board addFrame': '2026-12-21', 'edit board renameFrame': '2026-12-21' },
    },
  })
  try {
    await site.found()
    const requests: object[] = []
    const address = await site.chat(chatPage, undefined, (request) => {
      requests.push(request)
      const text = JSON.stringify({ reply: 'Proposed label', changes: [{ index: 0, value: 'Approved' }] })
      return Promise.resolve(
        Response.json({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text }] }] }),
      )
    })
    const boss = new Caller(
      site.office,
      await (await fetch(address + '/office-token', { method: 'POST', headers: { origin: address } })).text(),
    )
    const file = idIn(await boss.do('create', { type: 'board', title: 'Workgroup' }))
    const frame = { edit: 'addFrame', x: 0, y: 0, width: 130, height: 80, clip: true, label: 'Elsewhere' }
    await boss.edit(file, [frame, { ...frame, x: 260, label: 'Selected' }])
    const { page, problems } = await site.window({ width: 1600, height: 920 })
    const startup: string[] = []
    page.on('response', (r) => {
      const path = new URL(r.url()).pathname
      if (path === '/v1/me' || path === '/office-token') startup.push(path + ' ' + String(r.status()))
    })
    await page.goto(address)
    const search = page.getByRole('searchbox', { name: 'Search everything' }).first()
    await search.fill('Workgroup')
    await search.press('Enter')
    await page.locator('.ao-found-file').getByText('Workgroup', { exact: true }).click()
    await page.getByLabel('Choose a frame').selectOption({ label: 'Selected' })
    const access = page.getByLabel('Selection access')
    expect(await access.inputValue()).toBe('none')
    await access.selectOption('edit')
    await page.getByLabel('Message').fill('Rename this frame to Approved')
    await page.getByRole('button', { name: 'Send', exact: true }).click()
    await page.getByText('Proposed label', { exact: true }).waitFor({ timeout: 15000 })
    expect(await access.inputValue()).toBe('none')
    const card = page.getByLabel('Chat').locator('.ao-card')
    await card.click()
    await page.locator('.ao-board').getByRole('button', { name: 'Approved', exact: true }).waitFor()
    expect(await boss.lines(file)).toEqual(['Elsewhere', 'Approved'])
    expect(requests).toHaveLength(1)
    expect(JSON.stringify(requests)).not.toMatch(/Workgroup|Elsewhere/)
    await page.getByRole('button', { name: 'Undo all of this' }).click()
    await page.getByText('All of this is undone', { exact: true }).waitFor()
    expect(await boss.lines(file)).toEqual(['Elsewhere', 'Selected'])
    expect(startup.slice(0, 2)).toEqual(['/office-token 200', '/v1/me 200'])
    expect(problems).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
