import { scheduler } from 'node:timers/promises'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { agentOf, whomOf, holding, idIn, joins, listIn, type Caller } from '../server/test-office.ts'
import { ChatApp, everything, type Shown, type Wishes } from './chat-app.ts'
import { memo, model, slides } from './chat-files.ts'
import { cellsOf, Gate, until } from './hands.ts'
import { Site } from './site.ts'

const Row = giving({ by: Schema.String, via: Schema.String }),
  historyOf = async (who: Caller, id: string): Promise<readonly (typeof Row.Type)[]> =>
    listIn(await who.do('fetch', { id, what: 'history' }), 'changes', Row),
  grid = (shown: Shown) => shown.view.getByRole('grid'),
  cell = (shown: Shown, at: string) => shown.view.getByRole('gridcell', { name: new RegExp(`^${at} `) })
const save = (shown: Shown) => shown.view.getByRole('button', { name: 'Save' }),
  field = (shown: Shown, at: string) => shown.view.getByRole('textbox', { name: `New value for ${at}` })
const textOnly: NonNullable<Wishes['answers']> = async (_, go) => {
  const { content, isError } = await go()
  return { content, isError: isError === true }
}
async function types(shown: Shown, at: string, text: string): Promise<void> {
  await cell(shown, at).dblclick()
  await field(shown, at).fill(text)
}

describe('changing a file inside a chat app', () => {
  let site: Site, boss: Caller, agent: Caller, chat: ChatApp
  const fresh = async (): Promise<readonly [string, Shown]> => {
    const id = await model(boss),
      shown = await chat.show({ id })
    await shown.firstPicture()
    return [id, shown]
  }
  beforeAll(async () => {
    site = await Site.open()
    boss = (await site.found()).boss
    agent = await agentOf(boss)
    chat = await ChatApp.connect(site, agent)
  }, 900_000)
  afterAll(async () => {
    await chat.close()
    await site.close()
  })

  it('T23 saves a number that a person types, in the full editor too, and the history names them and says that it came through an agent', async () => {
    const [id, shown] = await fresh(),
      editor = await site.as(boss, `/files/${id}`)
    await editor.page.getByRole('grid').waitFor()
    await types(shown, 'F6', '1,100')
    await field(shown, 'F6').press('Enter')
    await cell(shown, 'F6').and(shown.view.getByLabel('F6 1,100')).waitFor()
    await shown.view.getByLabel('F8 577').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6:F8')).toEqual([[1100], [-523], [577]])
    await until(() => editor.page.getByRole('gridcell', { name: '1,100', exact: true }).count(), 1)
    expect((await historyOf(boss, id))[0]).toMatchObject({ via: 'agent', by: 'boss' })
    expect(shown.asked).toEqual([])
    expect(shown.problems).toEqual([])
    await editor.context.close()
    await shown.context.close()
  })
  it('T23 shows and changes a file in an app that hands the panel only the text of an answer', async () => {
    const id = await model(boss),
      before = await cellsOf(boss, id, 'Sheet1!F6'),
      shown = await chat.show({ id }, { answers: textOnly })
    await shown.firstPicture()
    await types(shown, 'F6', '1,100')
    await field(shown, 'F6').press('Enter')
    await shown.view.getByLabel('F8 577').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1100]])
    await shown.view.getByRole('button', { name: 'Undo' }).click()
    await until(() => shown.view.getByRole('button', { name: 'Undo' }).count(), 0)
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual(before)
    await shown.context.close()
  })
  it('T23 takes a formula, a percentage and an emptied cell as the full editor does, and takes the last change back', async () => {
    const [id, shown] = await fresh()
    await types(shown, 'F9', '=-200-16*2')
    await save(shown).click()
    await shown.view.getByLabel('F9 (232)').waitFor()
    await grid(shown).focus()
    await cell(shown, 'D10').click()
    await grid(shown).press('Delete')
    await shown.view.getByLabel('D10 empty').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!D10')).toEqual([[null]])
    await shown.view.getByRole('button', { name: 'Undo' }).click()
    await shown.view.getByLabel('D10 (74)').waitFor()
    await shown.view.getByRole('button', { name: 'Undo' }).click()
    await shown.view.getByLabel('F9 (216)').waitFor()
    await until(() => shown.view.getByRole('button', { name: 'Undo' }).count(), 0)
    await shown.context.close()
  })
  it('T23 changes a title on a slide and a paragraph of a document, and only the letters that are different', async () => {
    const deck = await slides(boss),
      doc = await memo(boss),
      shown = await chat.show({ id: deck }),
      title = shown.view.getByRole('button', { name: /^title: Revenue grew 12%/i })
    await shown.firstPicture()
    await title.dblclick()
    await shown.view.getByRole('textbox').fill('Revenue grew 14% in the third quarter')
    await save(shown).click()
    await shown.view.getByRole('button', { name: /Revenue grew 14% in the third quarter/ }).waitFor()
    expect(shown.calls.find((c) => c.name === 'edit')?.arguments).toMatchObject({
      edits: [{ edit: 'setText', text: '4', part: { from: 14, to: 15 } }],
    })
    await shown.view.getByRole('button', { name: 'Slide after' }).click()
    await shown.view.getByRole('button', { name: /What we ask the board/ }).waitFor()
    await shown.context.close()
    const paper = await chat.show({ id: doc }),
      paragraph = paper.view.getByRole('button', { name: /We expect the same pace/ })
    await paragraph.dblclick()
    await paper.view.getByRole('textbox').press('End')
    await paper.view.getByRole('textbox').pressSequentially(' Nobody knows more.')
    await save(paper).click()
    await paper.view.getByRole('button', { name: /half of what we need\. Nobody knows more\./ }).waitFor()
    expect(JSON.stringify(await boss.read(doc))).toContain('half of what we need. Nobody knows more.')
    await paper.context.close()
  })
  it('E03 asks in plain words when the agent changed the same number meanwhile, and neither is lost', async () => {
    const [id, shown] = await fresh()
    await types(shown, 'F6', '1200')
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1050]] }])
    await shown.view.getByText('Changed meanwhile').waitFor()
    expect(await field(shown, 'F6').inputValue()).toBe('1200')
    await field(shown, 'F6').press('Enter')
    const asks = shown.view.getByRole('alertdialog')
    await asks.getByText('Somebody changed F6 while you were typing. It is “1,050” now. You typed “1200”.').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1050]])
    await asks.getByRole('button', { name: 'Use mine' }).click()
    await shown.view.getByLabel('F6 1,200').waitFor()
    await types(shown, 'F9', '-1')
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!F9', values: [[-220]] }])
    await field(shown, 'F9').press('Enter')
    await asks.getByRole('button', { name: 'Keep theirs' }).click()
    await shown.view.getByLabel('F9 (220)').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F9')).toEqual([[-220]])
    await shown.context.close()
  })
  it('E03 does not ask when the agent changed something else meanwhile', async () => {
    const [id, shown] = await fresh()
    await types(shown, 'F9', '-230')
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!D6', values: [[900]] }])
    await field(shown, 'F9').press('Enter')
    await shown.view.getByLabel('F9 (230)').waitFor()
    await shown.view.getByLabel('D6 900').waitFor()
    expect(await shown.view.getByRole('alertdialog').count()).toBe(0)
    await shown.context.close()
  })
  it('T23 offers nothing to change to those who may only look', async () => {
    const id = await model(boss, 'Group budget', site.acme.shared),
      ada = await joins(site.office, site.acme, 'ada', 'viewer'),
      only = await ChatApp.connect(site, await agentOf(ada)),
      shown = await only.show({ id })
    await shown.firstPicture()
    await cell(shown, 'F8').dblclick()
    await shown.view.getByText('F8', { exact: true }).waitFor()
    expect(await shown.view.getByRole('textbox').count()).toBe(0)
    expect(await shown.view.getByRole('button', { name: /Change|Save|Undo/ }).count()).toBe(0)
    expect(await grid(shown).getAttribute('aria-readonly')).toBe('true')
    expect(await shown.view.locator('body').innerText()).not.toContain('=F6')
    await shown.context.close()
    await only.close()
  })
  it('T23 works with the keyboard alone', async () => {
    const [id, shown] = await fresh()
    await cell(shown, 'F6').click()
    for (const key of ['ArrowDown', 'ArrowDown', 'ArrowDown', 'ArrowRight']) await grid(shown).press(key)
    expect(await grid(shown).getAttribute('aria-activedescendant')).toBe('at-G9')
    await grid(shown).press('5')
    await field(shown, 'G9').press('Escape')
    await until(() => shown.view.getByRole('textbox').count(), 0)
    await grid(shown).press('F2')
    expect(await field(shown, 'G9').inputValue()).toBe('-231')
    await field(shown, 'G9').fill('-240')
    await field(shown, 'G9').press('Enter')
    await shown.view.getByLabel('G9 (240)').waitFor()
    expect(await grid(shown).getAttribute('aria-activedescendant')).toBe('at-G10')
    expect(await cellsOf(boss, id, 'Sheet1!G9')).toEqual([[-240]])
    await shown.context.close()
  })
  it('T23 follows the agent without being asked, at a calm pace, and not at all while nobody can see it', async () => {
    const [id, shown] = await fresh(),
      looks = (): number => shown.calls.filter((c) => c.name === 'fetch').length
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1001]] }])
    await shown.view.getByLabel('F6 1,001').waitFor()
    await shown.page.evaluate("outer.style.display = 'none'")
    await scheduler.wait(1_500)
    const before = looks()
    await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1002]] }])
    await scheduler.wait(9_000)
    expect(looks() - before).toBeLessThanOrEqual(1)
    await shown.page.evaluate("outer.style.display = 'block'")
    await shown.view.getByLabel('F6 1,002').waitFor({ timeout: 4_000 })
    await shown.bridge.teardownResource({})
    const last = looks()
    await scheduler.wait(7_000)
    expect(looks()).toBe(last)
    await shown.context.close()
  })
  it('T23 says that a linked number is not current when only its source has changed', async () => {
    const source = await model(boss),
      deck = await slides(boss, 'With a linked number')
    await boss.edit(deck, [
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: source, address: 'Sheet1!F6' },
    ])
    const shown = await chat.show({ id: deck })
    await shown.firstPicture()
    expect(await shown.view.getByText('1 number is not current').count()).toBe(0)
    await boss.edit(source, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1005]] }])
    await shown.view.getByText('1 number is not current').waitFor()
    await shown.context.close()
  })
  const afterAccessEnds = async (answers: typeof textOnly): Promise<string> => {
    const id = await model(boss, 'Group budget', site.acme.shared),
      mia = await joins(site.office, site.acme, 'mia', 'editor'),
      hers = await ChatApp.connect(site, await agentOf(mia)),
      shown = await hers.show({ id }, { answers })
    await shown.firstPicture()
    await types(shown, 'F6', '7')
    await boss.approve(
      await boss.send('share', {
        id: site.acme.shared,
        change: { kind: 'remove', from: whomOf(site.acme, 'mia') },
        changeId: boss.changeId(),
      }),
    )
    await shown.view.getByText('You have no access to this file any more, or it is gone').waitFor()
    expect(await shown.view.getByRole('grid').count()).toBe(0)
    const left = await shown.view.locator('body').innerText()
    await shown.context.close()
    await hers.close()
    return left
  }
  it('T23 says so and shows nothing more when access ends while it is open', async () => {
    expect(await afterAccessEnds((_, go) => go())).not.toContain('Group budget')
  })
  it('T23 says so and shows nothing more when access ends and the app hands over only the text of an answer', async () => {
    expect(await afterAccessEnds(textOnly)).not.toContain('Group budget')
  })
  it('T21 does a thing once, however late or often the chat app answers', async () => {
    const id = await model(boss),
      late = new Gate(),
      shown = await chat.show(
        { id },
        {
          twice: true,
          answers: async (asked, go) => {
            if (asked.name === 'edit') await late.wait()
            return go()
          },
        },
      )
    await shown.firstPicture()
    await types(shown, 'F6', '1300')
    await field(shown, 'F6').press('Enter')
    await shown.view.getByText('Saving').waitFor()
    await late.pass()
    await shown.view.getByLabel('F6 1,300').waitFor()
    expect(await historyOf(boss, id)).toHaveLength(2)
    await shown.context.close()
  })
  it('T21 says that no answer came, and sends the same again without doing it twice', async () => {
    const id = await model(boss),
      ids: unknown[] = []
    let isDeaf = true
    const shown = await chat.show(
      { id },
      {
        answers: async (asked, go) => {
          if (asked.name !== 'edit') return go()
          ids.push(asked.arguments?.['changeId'])
          const done = await go()
          return isDeaf ? new Promise(() => undefined) : done
        },
      },
    )
    await shown.firstPicture()
    await types(shown, 'F6', '1400')
    await field(shown, 'F6').press('Enter')
    await shown.view.getByText('No answer came').waitFor({ timeout: 45_000 })
    isDeaf = false
    await shown.view.getByRole('button', { name: 'Send again' }).click()
    await until(() => Promise.resolve(ids.length), 2)
    await until(() => shown.view.getByRole('alertdialog').count(), 0)
    expect(ids).toEqual([ids[0], ids[0]])
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1400]])
    expect(await historyOf(boss, id)).toHaveLength(2)
    await shown.context.close()
  }, 120_000)
  it('T23 shows a draft, says that it is one, and changes only the draft', async () => {
    const id = await model(boss),
      made = await agent.edit(id, [{ edit: 'setCells', at: 'Sheet1!F6', values: [[1500]] }], { draft: 'new' }),
      draft = idIn(made, 'draft'),
      shown = await chat.show({ id, draft })
    await shown.view.getByLabel('F6 1,500').waitFor()
    await shown.view.getByText('Draft', { exact: true }).waitFor()
    await types(shown, 'F9', '-300')
    await field(shown, 'F9').press('Enter')
    await shown.view.getByLabel('F9 (300)').waitFor()
    expect(await cellsOf(boss, id, 'Sheet1!F6')).toEqual([[1004]])
    expect(await cellsOf(boss, id, 'Sheet1!F9')).toEqual([[-216]])
    await shown.context.close()
  })
  it('T23 asks the chat about what is chosen, opens the full file there, and fills the screen', async () => {
    const id = await model(boss),
      shown = await chat.show(
        { id },
        { can: everything, context: { theme: 'dark', availableDisplayModes: ['inline', 'fullscreen'] } },
      )
    await shown.firstPicture()
    await cell(shown, 'F8').click()
    await shown.view.getByRole('button', { name: 'Ask about F8' }).click()
    await shown.view.getByRole('textbox', { name: 'Your question about F8' }).fill('Why is this so high?')
    await shown.view.getByRole('button', { name: 'Send' }).click()
    await until(() => Promise.resolve(shown.written), [`Why is this so high?\n\n(File ${id}, place "Sheet1!F8")`])
    await shown.view.getByRole('button', { name: 'Open in Agent Office' }).click()
    await until(() => Promise.resolve(shown.opened), [`${site.address}/files/${id}?place=Sheet1%21F8`])
    await shown.view.getByRole('button', { name: 'Full screen' }).click()
    await shown.view.getByRole('button', { name: 'Back to the chat' }).waitFor()
    expect(
      await shown.view
        .locator('.chat')
        .evaluate((all) => Math.abs(all.getBoundingClientRect().height - innerHeight) < 2),
    ).toBe(true)
    expect(shown.calls).toEqual(holding({ name: 'fetch' }))
    await shown.context.close()
  })
})
