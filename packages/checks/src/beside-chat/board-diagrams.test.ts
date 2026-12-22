import { ownList } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { idIn, joins, listIn } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

it('U02 A02 edits imported flows and ER entities and composes ordered messages across reopening and viewer access [cap:BO-15] [cap:BO-16] [cap:BO-17]', async () => {
  const current = await ownList()
  const names = [
    'addFrame',
    'renameFrame',
    'connectFrames',
    'reconnectFrames',
    'importFlow',
    'insertDiagram',
    'importDiagram',
  ]
  const edits = Object.fromEntries(names.map((name) => ['edit board ' + name, '2026-12-21']))
  const site = await Site.open({
    boardFrames: true,
    announced: { ...current, announced: { ...current.announced, ...edits } },
  })
  try {
    const team = await site.found(),
      { boss, shared } = team
    const viewer = await joins(site.office, team, 'reader', 'viewer')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Graphs', in: shared }))
    const port = z.object({ id: z.string() })
    const inspect = async () =>
      listIn(
        await viewer.read(id, { what: 'object' }),
        'objects',
        z.object({
          id: z.string(),
          text: z.string(),
          edge: z
            .object({
              from: port,
              to: port,
              semantic: z.object({ kind: z.string(), order: z.number().optional() }).optional(),
            })
            .optional(),
        }),
      )
    const { page, problems } = await site.as(boss, '/files/' + id, { width: 1560, height: 1000 })
    const label = (name: string) => page.getByLabel(name, { exact: true })
    const button = (name: string) => page.getByRole('button', { name, exact: true })
    const image = (name: string) => page.getByRole('img', { name, exact: true })
    const commit = (n: number) => until(async () => (await viewer.read(id))['revision'], n)
    await button('Add frame').waitFor()
    expect(await button('Diagram').count()).toBe(1)
    const open = async (y: number) => {
      await button('Diagram').click()
      await label('Diagram X').fill('-280')
      await label('Diagram Y').fill(String(y))
    }
    await open(-180)
    await label('Mermaid source').fill('flowchart LR; A[Draft] -->|check| B{Ready}; B --> C[Ship]')
    await button('Insert diagram').click()
    await commit(1)
    await image('check').waitFor()
    const flow = await inspect()
    const connector = z.string().parse(flow.find((f) => f.text === 'check')?.id),
      ship = z.string().parse(flow.find((f) => f.text === 'Ship')?.id)
    await label('Choose a connector').selectOption(connector)
    await label('Connector to').selectOption(ship)
    await button('Reconnect frames').click()
    await commit(2)
    expect((await inspect()).find((f) => f.id === connector)?.edge?.to.id).toBe(ship)
    await open(-50)
    await label('Mermaid source').fill('erDiagram; COMPANY ||--o{ ACCOUNT : owns')
    await button('Insert diagram').click()
    await commit(3)
    expect(await image('owns').textContent()).toContain('0..*')
    const account = z.string().parse((await inspect()).find((f) => f.text === 'ACCOUNT')?.id)
    await label('Choose a frame').selectOption(account)
    await label('Frame label').fill('Ledger')
    await button('Apply frame').click()
    await commit(4)
    const before = await inspect()
    expect(before.find((f) => f.id === account)?.text).toBe('Ledger')
    expect(before.find((f) => f.text === 'owns')?.edge?.to.id).toBe(account)
    await open(55)
    await label('Diagram type').selectOption('sequence')
    await label('Participant 1').fill('Client')
    await label('Participant 2').fill('Service')
    await label('Link label 1').fill('Read')
    await button('Add link').click()
    await label('Link from 2').selectOption('p2')
    await label('Link to 2').selectOption('p1')
    await label('Link label 2').fill('Result')
    await button('Insert diagram').click()
    await commit(5)
    const after = await inspect()
    const messages = after.filter((f) => f.edge?.semantic?.kind === 'message')
    expect(messages.map((f) => [f.text, f.edge?.semantic?.order])).toEqual([
      ['Read', 0],
      ['Result', 1],
    ])
    expect(messages[0]?.edge?.from.id).toBe(messages[1]?.edge?.to.id)
    await image('Result').waitFor()
    expect(await image('Read').getAttribute('transform')).not.toEqual(await image('Result').getAttribute('transform'))
    await button('Undo').click()
    await commit(6)
    expect(await inspect()).toEqual(before)
    await button('Redo').click()
    await commit(7)
    await page.reload()
    await image('Result').waitFor()
    expect(await inspect()).toEqual(after)
    await label('Choose a frame').selectOption({ label: 'Client' })
    await page.locator('line[stroke-dasharray]').first().waitFor({ state: 'attached' })
    const viewing = await site.as(viewer, '/files/' + id)
    await viewing.page.getByRole('img', { name: 'Result', exact: true }).waitFor()
    expect(await viewing.page.getByRole('button', { name: 'Diagram', exact: true }).count()).toBe(0)
    expect([...problems, ...viewing.problems].filter((e) => !e.includes('401'))).toEqual([])
  } finally {
    await site.close()
  }
}, 120000)
