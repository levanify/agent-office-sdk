import { expect, it } from 'vitest'
import { notesOf, readDeck } from '@office/deck'
import { given } from '../server/changed-in-office.ts'
import { idIn, joins } from '../server/test-office.ts'
import { Site } from './site.ts'
import { until } from './hands.ts'

const announced = {
  announced: {
    'edit deck addSlide': '2026-12-20',
    'edit deck setSlide': '2026-12-20',
    'edit deck setNotes': '2026-12-20',
  },
  able: {},
}
async function present(site: Site) {
  const team = await site.found(),
    { boss, shared } = team
  const id = idIn(await boss.do('create', { type: 'deck', title: 'Opening', in: shared }))
  for (let i = 0; i < 4; i++) await boss.edit(id, [{ edit: 'addSlide', layout: 'Blank', where: 'end' }])
  await boss.edit(id, [
    { edit: 'setSlide', slide: 'Slide 2', hidden: true },
    { edit: 'setNotes', slide: 'Slide 1', text: 'Private opening' },
    { edit: 'setNotes', slide: 'Slide 3', text: 'Private conclusion' },
  ])
  const { page, context } = await site.as(boss, '/files/' + id)
  const revision = async () => (await boss.do('fetch', { id, what: 'outline' }))['revision']
  const before = await revision()
  const selected = () =>
    page
      .getByRole('listbox', { name: 'Slides', exact: true })
      .getByRole('option', { selected: true })
      .evaluateAll((nodes) => nodes.map((n) => n.getAttribute('aria-label')))
  await until(selected, ['Slide 1'], 8)
  const opened = context.waitForEvent('page', { timeout: 10000 })
  await page.getByRole('button', { name: 'Presenter view', exact: true }).click({ timeout: 8000 })
  const audience = await opened
  const shown = async (n: number) => audience.getByLabel('Slide ' + n, { exact: true }).waitFor({ timeout: 6000 })
  await shown(1)
  const panel = page.getByRole('dialog', { name: 'Presenter view', exact: true })
  const button = (name: string) => panel.getByRole('button', { name, exact: true })
  const notes = () => panel.getByText(/^Private /).allTextContents()
  const privateOnly = async () => {
    expect(await audience.locator('body').innerHTML()).not.toContain('Private')
    expect(await audience.locator('button,output,select,textarea').count()).toBe(0)
    expect(await audience.locator('canvas').count()).toBe(1)
  }
  await until(notes, ['Private opening'], 5)
  return { page, audience, panel, shown, button, notes, selected, privateOnly, before, revision, team, id }
}
it('D12 exits the audience via Escape after hidden slide skip and blackout without resetting the selected slide [cap:SL-46]', async () => {
  const site = await Site.open({ announced })
  try {
    const { audience, panel, shown, button, selected, before, revision } = await present(site)
    await audience.locator('canvas').click()
    await until(() => audience.evaluate(() => document.fullscreenElement !== null), true, 5)
    await audience.keyboard.press('PageDown')
    await shown(3)
    await until(() => panel.getByRole('heading', { name: 'Slide 3', exact: true }).count(), 1, 5)
    await button('Black screen').click()
    await until(() => audience.locator('canvas').isHidden(), true, 5)
    await audience.keyboard.press('b')
    await shown(3)
    const closed = audience.waitForEvent('close', { timeout: 6000 })
    await audience.keyboard.down('Escape')
    await closed
    await panel.waitFor({ state: 'detached', timeout: 5000 })
    expect(await revision()).toBe(before)
    expect(await selected()).toEqual(['Slide 1'])
  } finally {
    await site.close()
  }
}, 90000)

it('D12 keeps only visible slides in the jump menu and synchronizes the private preview, elapsed timer and keyboard [cap:SL-46] [cap:SL-48]', async () => {
  const site = await Site.open({ announced })
  try {
    const { audience, panel, shown, button, notes, privateOnly, selected, before, revision } = await present(site)
    await privateOnly()
    expect(await panel.getByRole('heading', { name: 'Next · Slide 3', exact: true }).count()).toBe(1)
    const jump = panel.getByRole('combobox', { name: 'Jump to slide', exact: true })
    expect(await audience.locator('output').count()).toBe(0)
    expect(await jump.locator('option').allTextContents()).toEqual(['Slide 1', 'Slide 3', 'Slide 4'])
    await button('Pause timer').click()
    const time = () => panel.getByLabel('Elapsed time').textContent()
    await button('Resume timer').waitFor()
    const first = await time()
    await jump.selectOption({ label: 'Slide 4' })
    await shown(4)
    expect(await panel.getByRole('heading', { name: 'Last slide', exact: true }).count()).toBe(1)
    await audience.keyboard.press('ArrowLeft')
    await shown(3)
    await until(notes, ['Private conclusion'], 5)
    await privateOnly()
    await until(
      () => jump.evaluate((e) => (e instanceof HTMLSelectElement ? e.selectedOptions[0]?.textContent : null)),
      'Slide 3',
      4,
    )
    await audience.waitForTimeout(1200)
    expect(await time()).toBe(first)
    await button('Resume timer').click()
    await until(async () => (await time()) !== first, true, 5)
    await button('End show').click()
    await panel.waitFor({ state: 'detached', timeout: 5000 })
    expect(await revision()).toBe(before)
    expect(await selected()).toEqual(['Slide 1'])
  } finally {
    await site.close()
  }
}, 90000)

it('D11 D12 separates the public title from private coedited notes across presenter, audience and viewer [cap:SL-47] [cap:SL-48]', async () => {
  const site = await Site.open({ announced })
  try {
    const { team, id, page, panel, notes, shown, audience, privateOnly } = await present(site)
    const peer = await joins(site.office, team, 'speaker', 'editor')
    await peer.edit(id, [{ edit: 'setNotes', slide: 'Slide 1', text: 'Private update' }])
    await until(() => page.getByLabel('Notes for the speaker', { exact: true }).inputValue(), 'Private update', 10)
    const { deck } = readDeck(await given(peer, id))
    expect(notesOf(deck, deck.slides[0]?.path ?? '')).toBe('Private update')
    await privateOnly()
    await shown(1)
    const viewer = await joins(site.office, team, 'reader', 'viewer')
    expect(await viewer.read(id, { place: 'Slide 1/Notes' })).toMatchObject({ title: 'Opening', text: [] })
    const { page: limited } = await site.as(viewer, '/files/' + id)
    await limited.getByRole('button', { name: 'Present', exact: true }).waitFor({ timeout: 8000 })
    expect(await limited.getByRole('button', { name: 'Presenter view', exact: true }).count()).toBe(0)
    expect(await notes()).toEqual(['Private update'])
    await audience.close()
    await panel.waitFor({ state: 'detached', timeout: 5000 })
  } finally {
    await site.close()
  }
}, 90000)
