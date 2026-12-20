import { scheduler } from 'node:timers/promises'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { agentOf, numberIn, type Caller } from '../server/test-office.ts'
import { ChatApp } from './chat-app.ts'
import { model } from './chat-files.ts'
import { Site } from './site.ts'

describe('MCP open lifecycle before the first file view', () => {
  let site: Site, chat: ChatApp, owner: Caller, id: string, revision: number
  const cancelled = 'Stopped by the reader'
  beforeAll(async () => {
    site = await Site.open()
    owner = (await site.found()).boss
    id = await model(owner)
    revision = numberIn(await owner.read(id))
    chat = await ChatApp.connect(site, await agentOf(owner))
  }, 120_000)
  afterAll(async () => { await chat.close(); await site.close() })

  it('T22 never starts the missing-result fallback after cancellation or refusal [cap:WORK-K1]', async () => {
    const stopped = await chat.show({ id }, { cancelled })
    const refused = await chat.show({ id: 'a_0000000000000000' })
    try {
      await stopped.view.getByText(cancelled).waitFor()
      await refused.view.getByRole('alert').waitFor()
      await scheduler.wait(9_000)
      await stopped.bridge.teardownResource({})
      await refused.bridge.teardownResource({})
      expect([stopped.calls.map((call) => call.name), refused.calls.map((call) => call.name)]).toEqual([[], []])
      expect(await stopped.view.getByText(cancelled).count()).toBe(1)
      expect(await refused.view.getByRole('alert').count()).toBe(1)
      expect(numberIn(await owner.read(id))).toBe(revision)
    } finally { await stopped.context.close(); await refused.context.close() }
  }, 60_000)

  it('T22 ignores a late successful result on a canceled frame while a fresh frame opens [cap:WORK-K1]', async () => {
    const stopped = await chat.show({ id }, { cancelled })
    try {
      await stopped.view.getByText(cancelled).waitFor()
      await stopped.bridge.sendToolResult(await chat.call('open', { id }))
      await stopped.bridge.teardownResource({})
      expect(stopped.calls.map((call) => call.name)).toEqual([])
      expect(await stopped.view.getByText(cancelled).count()).toBe(1)
      expect(await stopped.view.getByRole('grid').count()).toBe(0)
    } finally { await stopped.context.close() }
    const fresh = await chat.show({ id })
    try {
      await fresh.firstPicture()
      await fresh.view.getByRole('gridcell', { name: 'F6 1,004' }).waitFor()
      expect(fresh.calls[0]?.name).toBe('fetch')
      expect(fresh.problems).toEqual([])
      expect(numberIn(await owner.read(id))).toBe(revision)
    } finally { await fresh.context.close() }
  }, 60_000)
})
