import { isRefusal } from '@office/core'
import { read, readDeck } from '@office/deck'
import { expect, it } from 'vitest'
import { given } from '../server/changed-in-office.ts'
import { agentOf, idIn, numberIn } from '../server/test-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = { announced: { 'edit deck addSlide': '2026-12-20', 'edit deck addInk': '2026-12-20' }, able: {} }
async function show(site: Site) {
  const { boss, shared } = await site.found()
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Review', in: shared }))
  for (let i = 0; i < 2; i++) await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  const revision = async () => numberIn(await boss.do('fetch', { id, what: 'outline' }))
  const before = await revision()
  const { context, page } = await site.as(boss, '/files/' + id)
  const opened = context.waitForEvent('page', { timeout: 10000 })
  await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
  const audience = await opened
  await audience.getByLabel('Slide 1', { exact: true }).waitFor({ timeout: 6000 })
  const panel = page.getByRole('dialog', { name: 'Presenter view', exact: true })
  const button = (name: string) => panel.getByRole('button', { name, exact: true })
  const lines = audience.locator('svg polyline'),
    dot = audience.locator('svg circle')
  const draw = async () => {
    const box = await audience.locator('svg').boundingBox()
    if (!box) throw new Error('Missing ink overlay')
    const { mouse } = audience
    await mouse.move(box.x + box.width * 0.25, box.y + box.height * 0.25)
    await mouse.down()
    await mouse.move(box.x + box.width * 0.75, box.y + box.height * 0.75, { steps: 4 })
    await mouse.up()
    await until(() => lines.count(), 1, 4)
  }
  const returned = async (place: string) => {
    const { deck } = readDeck(await given(boss, id))
    const content = read(deck, { what: 'content', role: 'editor', place, after: undefined, limit: 100 })
    if (isRefusal(content)) throw new Error('Missing saved ink')
    return content.text?.[0]
  }
  return { id, boss, audience, page, button, lines, dot, draw, returned, revision, before }
}
it('D12 D08 keeps the laser temporary and saves only the current slide stroke after explicit presenter action [cap:SL-49] [cap:CMD-DECK-ADD-INK]', async () => {
  const site = await Site.open({ announced })
  try {
    const { audience, button, lines, dot, draw, returned, revision, before } = await show(site)
    await button('Draw on slide').click()
    await draw()
    await button('Erase ink').click()
    await until(() => lines.count(), 0, 4)
    await draw()
    await button('Next slide').click()
    await audience.getByLabel('Slide 2', { exact: true }).waitFor({ timeout: 5000 })
    expect(await lines.count()).toBe(0)
    await draw()
    await button('Laser pointer').click()
    await audience.mouse.move(500, 350)
    await until(() => dot.count(), 1, 4)
    await until(() => dot.count(), 0, 5)
    expect(await lines.count()).toBe(1)
    expect(await revision()).toBe(before)
    const save = button('Save ink')
    expect(await save.count()).toBe(1)
    await save.click()
    await until(() => lines.count(), 0, 4)
    await until(revision, before + 1, 8)
    await button('End show').click()
    const saved = await returned('Slide 2/Ink 1')
    expect(saved?.ink).toHaveLength(1)
    const line = saved?.ink?.[0]
    expect(line?.length).toBeGreaterThan(1)
    for (const axis of ['x', 'y'] as const) {
      expect(line?.[0]?.[axis]).toBeCloseTo(0.25, 2)
      expect(line?.at(-1)?.[axis]).toBeCloseTo(0.75, 2)
    }
    expect(await revision()).toBe(before + 1)
  } finally {
    await site.close()
  }
}, 90000)
it('D12 T16 saves remote strokes only when a presenter commits and excludes live laser coordinates [cap:SL-49] [cap:CMD-DECK-ADD-INK] [cap:ACTION-SESSION]', async () => {
  const site = await Site.open({ announced })
  try {
    const { id, boss, button, lines, dot, returned, revision, before, page } = await show(site)
    const agent = overMcp(await agentOf(boss), site.address)
    const start = page.waitForResponse((r) => r.url().endsWith('/v1/session'), { timeout: 8000 })
    await button('Allow my agents to control this show').click()
    expect((await start).ok()).toBe(true)
    const send = async (control: Readonly<Record<string, unknown>>) => {
      const inspect = () => agent.do('session', { id, command: { action: 'inspect' } })
      const state = await inspect()
      const command = { action: 'send', session: state['session'], sequence: state['sequence'], control }
      const changeId = agent.changeId()
      const accepted = await agent.do('session', { id, command, changeId })
      expect(accepted).toMatchObject({ status: 'waiting', pending: { action: control['action'] } })
      expect((await agent.do('session', { id, command, changeId }))['sequence']).toBe(accepted['sequence'])
      await until(async () => (await inspect())['status'], 'active', 6)
    }
    const points = [
      { x: 0.25, y: 0.25 },
      { x: 0.5, y: 0.75 },
      { x: 0.75, y: 0.25 },
    ]
    await send({ action: 'ink', points })
    await send({ action: 'laser', x: 0.5, y: 0.5, ttl: 9000 })
    expect(await lines.count()).toBe(1)
    expect(await dot.count()).toBe(1)
    expect(await revision()).toBe(before)
    const save = button('Save ink')
    expect(await save.count()).toBe(1)
    await save.click()
    await until(revision, before + 1, 8)
    expect(await returned('Slide 1/Ink 1')).toMatchObject({ ink: [points] })
    await send({ action: 'ink', points })
    await button('Black screen').click()
    await until(() => lines.count(), 0, 5)
    expect(await save.isDisabled()).toBe(true)
    await button('End show').click()
    expect(await revision()).toBe(before + 1)
  } finally {
    await site.close()
  }
}, 90000)
