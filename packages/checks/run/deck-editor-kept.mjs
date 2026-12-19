const ben = { id: 'u_ben', name: 'Ben', colour: '#c2410c', connection: 'ben' }, other = (hand, edits) => hand.page.evaluate((e) => { globalThis.host.other(e) }, edits), count = (text, part) => text.split(part).length - 1
const held = (hand, at) => hand.page.evaluate(([b, place]) => { globalThis.host.others(place === '' ? [] : [{ ...b, place: `${globalThis.host.view().reader.slides[0].id}/${place}` }], place === '' ? [] : [[`${globalThis.host.view().reader.slides[0].id}/${place}`, b]]) }, [ben, at])
const notes = (hand, slide = 1) => hand.page.evaluate((n) => globalThis.notes(n), slide), holding = (hand) => hand.page.evaluate(() => globalThis.host.holding), box = (hand) => hand.page.getByLabel('Notes for the speaker')
const slowClipboard = (hand) => hand.page.evaluate(() => {
  for (const name of ['read', 'write']) { const real = navigator.clipboard[name].bind(navigator.clipboard); navigator.clipboard[name] = async (...with_) => { await new Promise((go) => { globalThis.clipboardMay = go }); return real(...with_) } }
}), clipboardMay = async (hand) => { await hand.page.evaluate(() => { globalThis.clipboardMay() }); await hand.page.waitForTimeout(150); await hand.calm() }
export const keptScenarios = [
  { name: 'T06 typing goes on after another file was looked at', async go(hand, test, picture) {
    const { page } = hand, words = async () => (await hand.one('Words')).text, at = await page.evaluate(() => `${globalThis.host.view().reader.slides[0].id}/${globalThis.said(1).find((s) => s.name === 'Words').id}`)
    await hand.click(200, 360); await hand.press('F2 End'); await page.keyboard.type(' first'); test(await holding(hand) === at, 'the box is held while it is written in'); await hand.settled(); await hand.settled(); test(await holding(hand) === undefined, 'and free once the words are saved')
    await page.evaluate(() => { globalThis.tab(false) }); await page.waitForTimeout(100); test(await holding(hand) === undefined, 'in another tab nothing is held'); await page.evaluate(() => { globalThis.tab(true) }); await page.waitForTimeout(150)
    await page.keyboard.type(' second'); await page.waitForTimeout(1_200); await hand.calm()
    test((await words()).endsWith(' first second'), `what was typed after coming back is saved (${await words()})`); 
    await page.keyboard.type(' third'); await page.evaluate(() => { globalThis.tab(false) }); await page.waitForTimeout(150); test((await words()).endsWith(' second third'), 'what was not saved yet is saved when the tab is left')
    await held(hand, at.split('/')[1]); await page.evaluate(() => { globalThis.tab(true) }); await page.waitForTimeout(150); await page.keyboard.type('x'); await page.waitForTimeout(150); await picture('taken'); test(await page.getByText('Ben is typing here').first().isVisible() && (await page.locator('.ao-kept-text').textContent()) === 'x', 'when Ben types there meanwhile, the page says so and gives the words back'); await hand.button('Close'); await held(hand, '')
  } },
  { name: 'E03 speaker notes that somebody else changes too', async go(hand, test, picture) {
    const { page } = hand, at = await page.evaluate(() => `${globalThis.host.view().reader.slides[0].id}/notes`)
    await box(hand).click(); await page.keyboard.type('Say this first'); await page.waitForTimeout(1_000); await hand.calm()
    test(await notes(hand) === 'Say this first', `notes are saved while typing (${await notes(hand)})`); await page.keyboard.type(','); test(await holding(hand) === at, 'and held while they are written')
    await page.keyboard.type(' then that'); await other(hand, [{ edit: 'setNotes', slide: 'Slide 1', text: 'From the agent. Say this first' }]); await page.keyboard.type(' too'); await hand.click(900, 40); await hand.settled()
    test(await notes(hand) === 'From the agent. Say this first, then that too' && await box(hand).inputValue() === await notes(hand), `both are kept (${await notes(hand)})`); test(await holding(hand) === undefined, 'nothing is held afterwards')
    await box(hand).click(); await page.keyboard.press('End'); await page.keyboard.type('!'); await page.keyboard.press('Backspace'); await page.waitForTimeout(100); await other(hand, [{ edit: 'setNotes', slide: 'Slide 1', text: 'New' }]); await hand.calm(); test(await box(hand).inputValue() === 'New', 'notes that were not changed here follow the file')
    await page.keyboard.press('End'); await page.keyboard.type(' words'); await other(hand, [{ edit: 'deleteSlides', slides: ['Slide 1'] }]); await hand.calm(); await page.waitForTimeout(100); await picture('notes-gone'); test((await page.locator('.ao-kept-text').textContent()).includes(' words'), 'when the slide is deleted, what was typed is shown to be copied'); await hand.button('Close')
  } },
  { name: 'E04 speaker notes that somebody else writes just now', async go(hand, test, picture) {
    const { page } = hand
    await held(hand, 'notes'); await box(hand).click(); await page.keyboard.type('mine'); await page.waitForTimeout(1_000); await hand.calm(); await picture('notes-held')
    test(await page.getByText('Ben is typing here').first().isVisible() && (await notes(hand)) === '', 'the page says who writes there, and nothing is saved'); if (await page.locator('dialog').count() > 0) await hand.button('Close'); await held(hand, '')
    await hand.click(200, 360); await hand.press('F2 End'); await hand.type(' and'); await box(hand).click(); await page.keyboard.type('one'); await hand.click(200, 360); await hand.press('F2 End'); await page.keyboard.type(' more'); const now = await holding(hand); await hand.settled(); await hand.settled()
    test(await notes(hand) === 'one' && (await hand.one('Words')).text.endsWith(' and more') && now?.endsWith('notes') === false, `going between notes and a shape saves both, and holds the one that is written in (${now})`)
  } },
  { name: 'D12 what was cut has been changed by somebody else', async go(hand, test, picture) {
    const { page } = hand
    await hand.click(160, 240); await hand.press('Mod+x'); await other(hand, [{ edit: 'setText', at: 'Slide 1/Plum', text: 'Written by Ben' }]); await hand.press('PageDown Mod+v'); await picture('cut-changed')
    test((await hand.one('Plum'))?.text === 'Written by Ben' && !(await hand.said(2)).some((s) => s.text === 'Written by Ben'), 'the shape of Ben stays where it is'); test(await page.getByText('What you cut has changed since').isVisible(), 'and the page says why')
    await hand.press('PageUp'); await hand.click(160, 240); await hand.press('Mod+x PageDown Mod+v'); test(await hand.one('Plum') === undefined && (await hand.said(2)).some((s) => s.text === 'Written by Ben'), 'cut again, it moves')
  } },
  { name: 'D12 a clipboard that answers late', async go(hand, test) {
    const { page } = hand, words = async () => (await hand.one('Words')).text, before = await words()
    await hand.click(160, 240); await hand.press('Mod+c'); await slowClipboard(hand)
    await page.mouse.click(...await hand.at(900, 500), { button: 'right' }); await page.getByRole('menuitem', { name: 'Paste' }).locator('visible=true').first().click(); await hand.press('PageDown'); const there = (await hand.said(2)).length, here = (await hand.said(1)).length; await clipboardMay(hand)
    test((await hand.said(2)).length === there && (await hand.said(1)).length === here, `a paste does not land on another slide (${(await hand.said(2)).length - there}, ${(await hand.said(1)).length})`); test(await page.getByText('Nothing was pasted').isVisible(), 'and the page says so')
    await hand.press('PageUp'); await hand.click(200, 360); await hand.press('F2 Home Shift+ArrowRight'); await page.mouse.click(...await hand.at(130, 362), { button: 'right' }); await page.getByRole('menuitem', { name: 'Cut' }).locator('visible=true').first().click(); await hand.press('End Shift+ArrowLeft'); await clipboardMay(hand); await page.waitForTimeout(900)
    test(await words() === before || await words() === before.slice(1), `what was chosen later is not cut (${await words()})`)
  } },
  { name: 'D12 keys right after the menu', async go(hand, test) {
    const { page } = hand, chosenIn = async (x, y, name) => { await page.mouse.click(...await hand.at(x, y), { button: 'right' }); return page.getByRole('menuitem', { name }).locator('visible=true').first().evaluate((item) => { item.click(); return document.activeElement.className }) }
    test(await chosenIn(900, 500, 'Select all') === 'ao-slide-keys', 'the slide has the keys at once'); await hand.press('Escape'); await hand.click(200, 360); await hand.press('F2 Home Shift+ArrowRight')
    test(await chosenIn(130, 362, 'Copy') === 'ao-writing-field', 'so has a text that is written in'); await hand.calm()
  } },
  { name: 'D12 a second finger', async go(hand, test) {
    const { page } = hand, line = await page.context().newCDPSession(page), [x, y] = await hand.at(160, 240), [toX, toY] = await hand.at(220, 300), point = (id, px, py) => ({ id, x: px, y: py }), touch = (type, ...touchPoints) => line.send('Input.dispatchTouchEvent', { type, touchPoints })
    await hand.click(160, 240); await touch('touchStart', point(1, x, y)); await touch('touchMove', point(1, x + 12, y + 12)); await touch('touchMove', point(1, toX, toY))
    await touch('touchStart', point(2, x + 300, y + 100)); await touch('touchMove', point(2, x + 340, y + 160)); await touch('touchEnd', point(2, x + 340, y + 160)); await hand.calm(); test((await hand.one('Plum')).x === 100, 'a second finger does not end the drag of the first')
    await touch('touchEnd'); await hand.calm(); const { x: nowX, y: nowY } = await hand.one('Plum'); test(Math.abs(nowX - 160) < 6 && Math.abs(nowY - 260) < 6, `the shape lies where the first finger left it (${nowX}, ${nowY})`)
    await hand.press('Escape'); const order = async () => (await page.evaluate(() => globalThis.host.server().slides.map((s) => s.id))).join(), before = await order(), strip = await page.locator('.ao-strip').boundingBox(), [left, top] = [strip.x + strip.width / 2, strip.y + 40]
    await page.mouse.move(left, top); await page.mouse.down(); await page.mouse.move(left, top + 20); await page.mouse.move(left, top + 170, { steps: 4 }); await touch('touchStart', point(2, x + 300, y + 100)); await touch('touchEnd'); await hand.calm(); test(await order() === before, 'a finger elsewhere does not let go of a slide that the mouse drags')
    await page.mouse.up(); await hand.calm(); test(await order() !== before, 'the mouse does')
  } },
  { name: 'D12 out of the slide by keyboard', async go(hand, test) {
    const { page } = hand, here = () => page.evaluate(() => { const e = document.activeElement; return e.closest('.ao-bar') ? 'toolbar' : e.closest('.ao-strip') ? 'strip' : e.closest('.ao-status') ? 'status' : e.closest('.ao-panel-room') ? 'panel' : e.classList.contains('ao-notes') ? 'notes' : e.classList.contains('ao-slide-keys') ? 'slide' : e.classList.contains('ao-writing-field') ? 'text' : e.tagName })
    const round = async (key, most = 8) => { const seen = []; for (let i = 0; i < most; i++) { await page.keyboard.press(key); seen.push(await here()) } return seen }
    await hand.click(160, 240); const seen = await round('F6'); test(['toolbar', 'strip', 'notes', 'status', 'slide'].every((part) => seen.includes(part)), `F6 reaches every part (${seen.join(', ')})`); test(await hand.chosen() === 'Plum', 'and the choice stays')
    const back = await round('Shift+F6'); test(['toolbar', 'strip', 'notes', 'status', 'slide'].every((part) => back.includes(part)), `Shift and F6 the other way (${back.join(', ')})`)
    await hand.click(200, 360); await hand.press('F2 End'); await page.keyboard.type(' typed'); await page.keyboard.press('F6'); test(await here() !== 'text', `out of a text (${await here()})`); await hand.settled(); test((await hand.one('Words')).text.endsWith(' typed'), 'and the words are saved')
    test(await page.locator('.ao-slide-keys').getAttribute('aria-description') !== null && await page.locator('.ao-notes').getAttribute('aria-description') !== null, 'a screen reader says how to leave')
  } },
  { name: 'L09 typing over a linked number', open: 'linked', async go(hand, test, picture) {
    const { page } = hand, words = async () => (await hand.one('Debt')).text, links = () => page.evaluate(() => globalThis.host.server().margin.links.length), card = page.locator('.ao-link-card'), into = async () => { await hand.click(200, 220); if (await page.locator('.ao-writing-field').count() === 0) await hand.press('F2'); await hand.press(`End${' ArrowLeft'.repeat(8)}`) }
    await into(); await page.keyboard.press('Backspace'); await card.waitFor({ timeout: 1_000 }); await page.keyboard.type('51'); await page.waitForTimeout(1_200); await picture('link-card'); const inside = async () => { const a = await card.boundingBox(), room = await page.locator('.ao-slide-area').boundingBox(); return a.x >= room.x && a.y >= room.y && a.x + a.width <= room.x + room.width && a.y + a.height <= room.y + room.height }; test(await inside(), 'the card is whole on the page')
    await other(hand, [{ edit: 'setPosition', shapes: ['Slide 1/Debt'], x: 780, y: 490, width: 170 }]); await page.waitForTimeout(200); await picture('link-card-edge'); test(await inside(), 'at the corner of the slide too'); await other(hand, [{ edit: 'setPosition', shapes: ['Slide 1/Debt'], x: 100, y: 200, width: 400 }])
    test((await card.textContent()).includes('Model!C12') && await words() === 'Net debt is 48.2 million', 'the page asks in plain words at the first letter, and nothing is saved meanwhile'); test(await page.evaluate(() => document.activeElement?.className) === 'ao-writing-field', 'the keys stay with the text')
    await page.getByRole('button', { name: 'Keep the link' }).click(); await hand.settled(); test(await words() === 'Net debt is 48.2 million' && await links() === 1 && await card.count() === 0, 'Keep the link leaves the number as it was')
    await into(); await page.keyboard.press('Backspace'); await page.keyboard.type('51'); await page.keyboard.press('Escape'); await hand.calm(); await picture('link-question'); test(await page.getByText('Type over a linked number?').isVisible() && await words() === 'Net debt is 48.2 million', 'leaving the text asks the same in a question'); await hand.button('Keep the link'); test(await links() === 1 && await words() === 'Net debt is 48.2 million', 'where the link can be kept too')
    await into(); await page.keyboard.press('Backspace'); await page.keyboard.type('51'); await page.getByRole('button', { name: 'Type over it' }).click(); await hand.settled(); test(await words() === 'Net debt is 48.51 million' && await links() === 0, `Type over it saves what was typed, and the link goes (${await words()})`)
    await page.keyboard.type('7'); await hand.settled(); await hand.settled(); test(await words() === 'Net debt is 48.517 million', `and typing goes on (${await words()}, ${await page.evaluate(() => document.activeElement?.className)})`)
  } },
]
