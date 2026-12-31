import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { agentOf, idIn } from '../server/test-office.ts'
import { until } from './hands.ts'
import { Site } from './site.ts'

const source = '{\n\t"rate": 3,  \n\n  "paid": true\n}  '
const run = Schema.Struct({
  from: Schema.Int,
  to: Schema.Int,
  font: Schema.String,
  colour: Schema.optional(Schema.String),
})
const snapshot = Schema.Struct({
  revision: Schema.Int,
  objects: Schema.Tuple([Schema.Struct({ id: Schema.String, text: Schema.String, runs: Schema.Array(run) })]),
})

async function sample(page: Page) {
  await page.getByRole('button', { name: 'Insert', exact: true }).click()
  await page.getByRole('menu', { name: 'Insert' }).waitFor()
  const item = page.getByRole('menuitem', { name: 'Code sample', exact: true })
  expect(await item.count()).toBe(1)
  await item.click()
  const dialog = page.getByRole('dialog', { name: 'Code sample' })
  await dialog.waitFor()
  return {
    contents: dialog.getByRole('textbox', { name: 'Source code' }),
    language: dialog.getByRole('combobox', { name: 'Language' }),
    theme: dialog.getByRole('combobox', { name: 'Theme' }),
    apply: dialog.getByRole('button', { name: 'Apply' }),
    cancel: dialog.getByRole('button', { name: 'Cancel' }),
  }
}

it('W08 pastes, copies and restyles one indented code sample without replacing a newer revision [cap:DO-10]', async () => {
  const site = await Site.open()
  try {
    const { boss } = await site.found()
    const id = idIn(await boss.do('create', { type: 'document', title: 'Source' }))
    await boss.edit(id, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Before' }] }])
    const agent = await agentOf(boss)
    async function inspect() {
      const {
        revision,
        objects: [entry],
      } = Schema.decodeUnknownSync(snapshot)(await agent.read(id, { what: 'object', place: 'paragraph 1' }))
      return { revision, ...entry }
    }
    const before = await inspect()
    const { page } = await site.as(boss, '/files/' + id, { width: 1600, height: 900 })
    const first = await sample(page)
    expect(await first.contents.inputValue()).toBe('Before')
    await first.contents.fill('')
    expect(await first.apply.isDisabled()).toBe(true)
    await page.evaluate((text) => navigator.clipboard.writeText(text), source)
    await first.contents.press('ControlOrMeta+v')
    expect(await first.contents.inputValue()).toBe(source)
    await first.language.selectOption({ label: 'JSON' })
    await first.theme.selectOption({ label: 'Dark' })
    await first.apply.click()
    await until(async () => (await inspect()).revision, before.revision + 1)
    const dark = await inspect()
    expect(dark).toMatchObject({ id: before.id, text: source })
    expect(dark.runs.every((r) => r.font === 'Liberation Mono')).toBe(true)
    function at(word: string) {
      const index = source.indexOf(word)
      return dark.runs.find((r) => r.from <= index && r.to > index)?.colour?.toUpperCase()
    }
    expect([at('"rate"'), at('3'), at('true')]).toEqual(['#8EC9FF', '#CBB5FF', '#FFB885'])
    await page.reload()
    const again = await sample(page)
    expect(await again.contents.inputValue()).toBe(source)
    expect(await again.language.inputValue()).toBe('json')
    expect(await again.theme.inputValue()).toBe('dark')
    await again.language.selectOption({ label: 'Plain text' })
    await again.theme.selectOption({ label: 'Light' })
    await again.apply.click()
    await until(async () => (await inspect()).revision, dark.revision + 1)
    const plain = await inspect()
    expect(plain).toMatchObject({ id: before.id, text: source })
    expect([...new Set(plain.runs.map((r) => r.colour?.toUpperCase()))]).toEqual(['#20262D'])
    await page.evaluate(() => navigator.clipboard.writeText('waiting'))
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.press('ControlOrMeta+c')
    await until(() => page.evaluate(() => navigator.clipboard.readText()), source)
    const draft = await sample(page)
    await draft.contents.fill('Pending')
    await agent.edit(id, [{ edit: 'setText', at: before.id, text: 'New words' }])
    await until(() => draft.apply.isDisabled(), true)
    expect(await draft.contents.inputValue()).toBe('Pending')
    await draft.cancel.click()
    expect(await inspect()).toMatchObject({ id: before.id, text: 'New words', revision: plain.revision + 1 })
  } finally {
    await site.close()
  }
}, 180_000)
