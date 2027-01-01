import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, listIn, numberIn, type Caller } from '../server/test-office.ts'
import { ChatApp, type Wishes } from './chat-app.ts'
import { model } from './chat-files.ts'
import { cellsOf } from './hands.ts'
import { Site } from './site.ts'

const place = 'Sheet1!F6'
const textOnly: NonNullable<Wishes['opening']> = ({ content }) => ({ content })

describe('working through a chat host with no direct connection', () => {
  let site: Site, owner: Caller, chat: ChatApp
  beforeAll(async () => {
    site = await Site.open()
    owner = (await site.found()).boss
    chat = await ChatApp.connect(site, await agentOf(owner))
  }, 240_000)
  afterAll(async () => {
    await chat.close()
    await site.close()
  })

  it('T09 keeps the target on retry after losing the first host fetch [cap:WORK-K1]', async () => {
    const id = await model(owner)
    let offline = true
    const shown = await chat.show(
      { id, place },
      {
        answers: async (_, go) => {
          if (offline) throw new Error('The host lost its connection')
          return go()
        },
      },
    )
    try {
      await shown.view.getByText('The file cannot be reached just now').waitFor()
      expect(await shown.view.getByRole('grid').count()).toBe(0)
      await shown.context.setOffline(true)
      offline = false
      await shown.view.getByRole('button', { name: 'Try again' }).click()
      await shown.firstPicture()
      expect(shown.calls[1]?.arguments?.['place']).toBe(place)
      expect(await shown.view.getByRole('gridcell', { selected: true, name: 'F6 1,004' }).count()).toBe(1)
      expect(shown.calls.every((call) => call.name === 'fetch')).toBe(true)
      expect(shown.asked).toEqual([])
    } finally {
      await shown.context.close()
    }
  }, 60_000)

  it('T09 preserves the copyable location when only open text survives and server tools are absent [cap:WORK-K1]', async () => {
    const id = await model(owner)
    const shown = await chat.show({ id, place }, { can: {}, opening: textOnly })
    try {
      await shown.view.getByText('This chat app cannot show files here').waitFor()
      expect(await shown.view.getByText(`${site.address}/files/${id}?place=Sheet1!F6`, { exact: true }).count()).toBe(1)
      expect(await shown.view.getByRole('grid').count()).toBe(0)
      expect(shown.calls).toEqual([])
    } finally {
      await shown.context.close()
    }
  }, 60_000)

  it('T09 ignores unrelated or unreadable text in place of an open result [cap:WORK-K1]', async () => {
    const id = await model(owner)
    for (const text of ['No link', JSON.stringify({ url: site.address + '/files/a_other' })]) {
      const shown = await chat.show(
        { id, place },
        { can: { openLinks: {} }, opening: () => ({ content: [{ type: 'text', text }] }) },
      )
      try {
        await shown.view.getByText('This chat app cannot show files here').waitFor()
        expect(await shown.view.getByRole('button').count()).toBe(0)
        expect(await shown.view.locator('.chat-address').count()).toBe(0)
        expect(shown.calls).toEqual([])
        expect(shown.problems).toEqual([])
      } finally {
        await shown.context.close()
      }
    }
  }, 60_000)

  it('T09 polls and saves in a narrow offline frame after the host drops open metadata [cap:WORK-K1]', async () => {
    const id = await model(owner),
      revision = numberIn(await owner.read(id))
    const shown = await chat.show(
      { id, place },
      {
        opening: textOnly,
        size: { width: 364, height: 700 },
        context: { containerDimensions: { width: 340, height: 300 } },
      },
    )
    try {
      await shown.firstPicture()
      await shown.context.setOffline(true)
      const { view } = shown
      expect(
        await view
          .locator('html')
          .evaluate((root) => [
            navigator.onLine,
            innerWidth,
            innerHeight,
            root.scrollWidth <= innerWidth,
            root.scrollHeight <= innerHeight,
          ]),
      ).toEqual([false, 340, 300, true, true])
      expect(
        await view
          .locator('[data-scrolls]')
          .evaluate((pane) => pane.clientHeight > 60 && pane.scrollHeight > pane.clientHeight),
      ).toBe(true)
      await owner.edit(id, [{ edit: 'setCells', at: place, values: [[1200]] }])
      const selected = view.getByRole('gridcell', { name: 'F6 1,200', selected: true })
      await selected.waitFor()
      expect(shown.calls.some((c) => c.name === 'fetch' && c.arguments?.['since'] === revision)).toBe(true)
      await selected.click()
      const field = view.getByRole('textbox', { name: 'New value for F6' })
      await field.fill('1,300')
      await field.press('Enter')
      await view.getByRole('gridcell', { name: 'F6 1,300' }).waitFor()
      expect(await cellsOf(owner, id, place)).toEqual([[1300]])
      const changes = listIn(
        await owner.do('fetch', { id, what: 'history' }),
        'changes',
        Schema.Struct({ by: Schema.String, via: Schema.String }),
      )
      expect(changes[0]).toEqual({ by: 'boss', via: 'agent' })
      expect(shown.asked).toEqual([])
      expect(shown.problems).toEqual([])
      process.stdout.write('Embedded Chrome ' + String(shown.context.browser()?.version()) + '\n')
    } finally {
      await shown.context.close()
    }
  }, 60_000)
})
