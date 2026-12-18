import { nameGoes } from './name-tags.mjs'
const near = (a, b, by = 1) => Math.abs(a - b) <= by
const other = (hand, edits) => hand.page.evaluate((e) => { globalThis.host.other(e) }, edits)
const ben = { id: 'u_ben', name: 'Ben', colour: '#c2410c', connection: 'ben' }
export const peopleScenarios = [
  { name: 'U05 a deck that was just opened, whose fonts come later', go: () => undefined },
  { name: 'U05 the name of another person', async go(hand, test) {
    const at = (name) => hand.page.evaluate((n) => `${globalThis.host.view().reader.slides[0].id}/${globalThis.said(1).find((s) => s.name === n).id}`, name)
    await nameGoes(hand.page, { canvas: '.ao-slide-picture + .ao-slide-picture', here: await at('Pear'), there: await at('Plum') }, test)
  } },
  { name: 'E03 somebody else changes the same slide', async go(hand, test, picture) {
    await hand.click(160, 240); const plum = await hand.one('Plum')
    await hand.page.evaluate((b) => { globalThis.host.others([{ ...b, place: `${globalThis.host.view().reader.slides[0].id}/${globalThis.said(1).find((s) => s.name === 'Pear').id}` }]) }, ben)
    await hand.drag([160, 240], [220, 300], { hold: true }); await other(hand, [{ edit: 'setPosition', shapes: ['Slide 1/Pear'], x: 420 }, { edit: 'setText', at: 'Slide 1/Words', text: 'Changed by Ben' }]); await hand.calm(); await picture('others'); await hand.page.mouse.up(); await hand.calm()
    const now = await hand.one('Plum'); test(near(now.x, 160, 6) && await hand.chosen() === 'Plum', 'a drag goes on while Ben changes another shape, and the choice stays'); test((await hand.one('Pear')).x === 420 && plum.x === 100, 'and the change of Ben is there')
    await other(hand, [{ edit: 'addSlide', layout: 'Title and Content', where: 'start' }]); await hand.calm(); test(await hand.number() === 2 && await hand.chosen() === 'Plum', 'a slide before it moves nothing on the screen')
    await other(hand, [{ edit: 'deleteShapes', shapes: ['Slide 2/Plum'] }]); await hand.calm(); test((await hand.chosen()).startsWith('Slide'), 'a deleted shape is not chosen any more')
    await hand.page.evaluate(() => { globalThis.host.others([]) })
  } },
  { name: 'E03 two people write in one text', async go(hand, test, picture) {
    await hand.click(200, 360); await hand.press('F2 End'); await hand.page.keyboard.type(' and mine'); await other(hand, [{ edit: 'setText', at: 'Slide 1/Words', text: 'Ben: ', part: { from: 0, to: 0 } }]); await hand.type(' too')
    test((await hand.one('Words')).text === 'Ben: A text box with a few words in it and mine too', `both are kept (${(await hand.one('Words')).text})`); await picture('two-write')
    await other(hand, [{ edit: 'deleteShapes', shapes: ['Slide 1/Words'] }]); await hand.calm(); test(await hand.page.locator('.ao-caret').count() === 0, 'when the box is deleted the caret leaves')
  } },
  { name: 'E04 a shape that somebody types in is held', async go(hand, test, picture) {
    await hand.page.evaluate((b) => { const at = `${globalThis.host.view().reader.slides[0].id}/${globalThis.said(1).find((s) => s.name === 'Words').id}`; globalThis.host.others([{ ...b, place: at }], [[at, b]]) }, ben)
    await hand.click(200, 360); await hand.press('F2'); await hand.page.keyboard.type('no'); await hand.calm(); await hand.page.waitForTimeout(200); await picture('held')
    test(await hand.page.getByText('Ben is typing here').first().isVisible(), 'the page says who types there'); test((await hand.one('Words')).text === 'A text box with a few words in it', 'and nothing is changed'); if (await hand.page.locator('dialog').count() > 0) await hand.button('Close')
    await hand.page.evaluate(() => { globalThis.host.others([]) })
  } },
  { name: 'E05 offline and back', async go(hand, test, picture) {
    await hand.page.evaluate(() => { globalThis.host.online(false) }); await hand.click(160, 240); await hand.page.mouse.move(...await hand.at(160, 240)); await hand.page.mouse.down(); await hand.page.mouse.move(...await hand.at(160, 420), { steps: 5 }); await hand.page.mouse.up(); await hand.page.waitForTimeout(100)
    test(await hand.page.getByText('Offline. 1 change is waiting to be saved').isVisible(), 'the page says that a change waits'); test((await hand.one('Plum')).y === 200, 'and the server has the old place'); await picture('offline')
    await other(hand, [{ edit: 'setText', at: 'Slide 1/Plum', text: 'Ben' }]); await hand.page.evaluate(() => { globalThis.host.online(true) }); await hand.calm(); const plum = await hand.one('Plum'); test(plum.y > 300 && plum.text === 'Ben', 'back online both changes are there')
  } },
  { name: 'R01 a change that was refused stays visible', async go(hand, test, picture) {
    await hand.page.evaluate(() => { globalThis.host.online(false) }); await hand.click(160, 240); await hand.page.keyboard.press('ArrowRight'); await hand.page.waitForTimeout(50); await other(hand, [{ edit: 'deleteShapes', shapes: ['Slide 1/Plum'] }]); await hand.page.evaluate(() => { globalThis.host.online(true) }); await hand.calm(); await hand.page.waitForTimeout(150); await picture('refused')
    test(await hand.page.getByText('A change was not saved').isVisible(), 'the page says that the change was not saved'); await hand.button('Close')
  } },
  { name: 'E01 a viewer and a commenter', async go(hand, test, picture) {
    await hand.page.evaluate(() => { globalThis.host.becomes('viewer') }); await hand.calm(); const from = await hand.count(); await hand.click(160, 240); await hand.drag([160, 240], [260, 340]); await hand.press('Delete ArrowRight'); await hand.page.keyboard.type('x'); await hand.page.mouse.dblclick(...await hand.at(160, 240)); await hand.press('Mod+d Mod+v'); await picture('viewer')
    test(await hand.count() === from && (await hand.one('Plum')).x === 100, 'a viewer changes nothing'); test(await hand.page.getByRole('button', { name: 'Text box' }).isDisabled(), 'and the controls are off')
    await hand.page.evaluate(() => { globalThis.host.becomes('commenter') }); await hand.press('Escape'); await hand.click(160, 240); await hand.item('Links, sources and checks', 'Comment'); const box = hand.page.getByLabel('Write a comment'); await box.fill('Is this right?'); await hand.button('Comment'); await picture('commenter'); test((await hand.received()).at(-1).edit === 'addComment', 'a commenter comments'); await hand.page.evaluate(() => { globalThis.host.becomes('editor') })
  } },
]
