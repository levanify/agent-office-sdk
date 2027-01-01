import type { Page } from 'playwright-core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { sheetWith } from '../server/changed-in-office.ts'
import { overMcp } from '../server/over-mcp.ts'
import { agentOf, joins } from '../server/test-office.ts'
import { saved, toCell, until } from './hands.ts'
import { Site } from './site.ts'

const cell = 'Sheet1!A1'
const note = (page: Page) => page.getByRole('textbox', { name: 'Write a note' })
const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true })

async function openNotes(page: Page) {
  await page.getByRole('grid').waitFor()
  await toCell(page, 'A1')
  await button(page, 'Insert and delete').click()
  await page.getByRole('menuitem', { name: /^Comment/ }).click()
  await note(page).waitFor()
  await page.getByRole('heading', { name: /^Note on A1/ }).waitFor()
}

async function warning(page: Page, message: RegExp) {
  const dialog = page.getByRole('dialog', { name: 'That cannot be done' })
  await dialog.getByText(message).waitFor()
  await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
  await dialog.waitFor({ state: 'hidden' })
}

it('S26 edits and restores a private note beside a discussion while a second writer changes it [cap:SH-65] [cap:CMD-SPREADSHEET-SET-NOTE]', async () => {
  const site = await Site.open()
  try {
    const team = await site.found()
    const editor = await joins(site.office, team, 'clara', 'editor')
    const commenter = await joins(site.office, team, 'eli', 'commenter')
    const id = await sheetWith(team.boss, 'Costs', [[37, 82]], team.shared)
    const peer = overMcp(await agentOf(team.boss), site.address)
    const read = async () => {
      const answer = await peer.read(id, { what: 'object', place: cell })
      const [object] = Schema.decodeUnknownSync(
        Schema.Tuple([
          Schema.Struct({ cell: Schema.Struct({ value: Schema.Finite, note: Schema.optional(Schema.String) }) }),
        ]),
      )(answer['objects'])
      return [answer['revision'], object.cell.value, object.cell.note ?? null]
    }
    const path = '/files/' + id
    const author = await site.as(editor, path, { width: 1600, height: 900 })
    const { page } = author
    await openNotes(page)
    await saved(page)
    await page.getByText(/Nobody can reply to it/).waitFor()
    await note(page).fill('Price before freight')
    await button(page, 'Add the note').click()
    await until(read, [2, 37, 'Price before freight'])
    await page.getByText('No comments yet').waitFor()
    await page.getByRole('button', { name: /^Undo \(/ }).click()
    await until(read, [3, 37, null])
    await until(() => note(page).inputValue(), '')
    await page.getByRole('button', { name: /^Redo \(/ }).click()
    await until(read, [4, 37, 'Price before freight'])
    await page.reload()
    await openNotes(page)
    expect(await note(page).inputValue()).toBe('Price before freight')
    await page.getByRole('textbox', { name: 'Write a comment' }).fill('Can we discuss this?')
    await button(page, 'Comment').click()
    await warning(page, /either a note or a comment/)
    expect(await read()).toEqual([4, 37, 'Price before freight'])
    await note(page).fill('My updated price')
    await peer.edit(id, [
      { edit: 'setNote', cell, text: 'Price after freight' },
      { edit: 'addComment', at: 'Sheet1!B1', text: 'Review taxes' },
    ])
    await page.getByRole('article').getByText('Review taxes').waitFor()
    await button(page, 'Save the note').click()
    await warning(page, /Somebody changed this while you wrote.*Price after freight/)
    expect(await note(page).inputValue()).toBe('My updated price')
    expect(await read()).toEqual([5, 37, 'Price after freight'])
    await button(page, 'Save the note').click()
    await until(read, [6, 37, 'My updated price'])
    const second = await site.as(commenter, path, { width: 1600, height: 900 })
    await openNotes(second.page)
    expect(await note(second.page).isDisabled()).toBe(true)
    expect(await note(second.page).inputValue()).toBe('')
    expect(await button(second.page, 'Delete the note').count()).toBe(0)
    const thread = second.page.getByRole('article')
    await thread.getByText('Review taxes').waitFor()
    await thread.getByRole('textbox', { name: 'Reply' }).fill('Checked the rates')
    await thread.getByRole('button', { name: 'Reply', exact: true }).click()
    await page.getByRole('article').getByText('Checked the rates').waitFor()
    expect(await read()).toEqual([7, 37, 'My updated price'])
    await button(page, 'Delete the note').click()
    await until(read, [8, 37, null])
    await page.reload()
    await openNotes(page)
    expect(await note(page).inputValue()).toBe('')
    await page.getByRole('article').getByText('Checked the rates').waitFor()
    expect([...author.problems, ...second.problems]).toEqual([])
  } finally {
    await site.close()
  }
}, 180_000)
