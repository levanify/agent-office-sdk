const composes = async (hand) => { const line = await hand.page.context().newCDPSession(hand.page); return { shows: async (text) => { await line.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length }); await hand.page.waitForTimeout(60) }, ends: async (text) => { await line.send('Input.insertText', { text }); await hand.saved() } } }
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b), unfinished = (hand) => hand.page.evaluate(() => globalThis.host.view().unfinished)
const slowClipboard = (hand) => hand.page.evaluate(() => {
  const { clipboard } = navigator, waiting = [], later = (name) => { const real = clipboard[name].bind(clipboard); clipboard[name] = (...given) => new Promise((go, no) => { waiting.push(() => { real(...given).then(go, no) }) }) }
  later('write'); later('read'); globalThis.clipboardAnswers = () => { for (const go of waiting.splice(0)) go() }
})
const answers = async (hand) => { await hand.page.evaluate(() => { globalThis.clipboardAnswers() }); await hand.page.waitForTimeout(200); await hand.saved() }
const withKeys = (hand) => hand.page.evaluate(() => { const { activeElement: on } = document; return on.className === 'ao-writing-field' ? 'page' : on.closest('[data-round]')?.className.split(' ')[0] })
export const keptScenarios = [
  { name: 'K46 an input method over chosen words', async go(hand, test, picture) {
    const before = await hand.texts(), ime = await composes(hand), [first, second] = before; await hand.choose(1, 7, 4, 2); const from = await hand.count()
    await ime.shows('\u306B'); await ime.shows('\u306B\u307B'); await picture('composed-over'); test(await hand.page.locator('.ao-composed').textContent() === '\u306B\u307B', 'the word can be seen while it is composed'); test(same(await hand.texts(), before) && await hand.count() === from, 'and nothing is deleted before it is final'); test(await unfinished(hand) === 1, 'it counts as unfinished')
    await ime.shows(''); await hand.page.waitForTimeout(900); test(same(await hand.texts(), before) && await hand.count() === from && await unfinished(hand) === 0, 'given up, everything is as it was')
    await ime.shows('\u306B'); await ime.ends('\u65E5\u672C'); const after = await hand.texts(); test(after.join('').startsWith(`${first.slice(0, 7)}\u65E5\u672C${second.slice(4)}`) && await hand.count() === from + 1, `final, it takes the place of the chosen words, in one change (${after[0]})`); await hand.press('Mod+z')
    test(same(await hand.texts(), before), 'and one undo brings them back'); await hand.choose(1, 0, 7); await ime.shows('\u306B'); await ime.shows(''); await hand.page.waitForTimeout(900); test(same(await hand.texts(), before), 'the same inside one paragraph')
  } },
  { name: 'K37 out of the text and back with the keyboard', async go(hand, test, picture) {
    await hand.click(1, 7); const seen = []; for (let i = 0; i < 3; i++) { await hand.press('F6'); seen.push(await withKeys(hand)) } test(same(seen, ['ao-status', 'ao-bar', 'page']), `F6 goes round (${seen.join(', ')})`); await hand.press('Shift+F6'); await picture('round'); test(await withKeys(hand) === 'ao-bar', 'Shift and F6 goes from the text to the toolbar'); await hand.press('F6'); await hand.page.keyboard.type('x'); await hand.saved(); test((await hand.text(1)).startsWith('Revenuex'), 'and the text goes on where it was'); test(await hand.page.locator('.ao-writing-field').getAttribute('aria-description') !== null, 'a screen reader says how to leave')
  } },
  { name: 'W09 a slow clipboard', async go(hand, test) {
    await hand.page.context().grantPermissions(['clipboard-read', 'clipboard-write']); const before = await hand.texts(); await slowClipboard(hand); await hand.choose(1, 0, 7); await hand.item('More', 'Cut').catch(async () => { await hand.page.mouse.click(...await hand.at(1, 3), { button: 'right' }); await hand.page.getByRole('menuitem', { name: 'Cut' }).click() })
    await hand.choose(2, 0, 4); await answers(hand); const cut = await hand.texts(); test(cut[0] === before[0].slice(7) && cut[1] === before[1], `the words that were cut are gone, and not those chosen later (${cut[0]})`)
    await hand.click(1, 0); await hand.page.mouse.click(...await hand.at(1, 0), { button: 'right' }); await hand.page.getByRole('menuitem', { name: 'Paste' }).first().click(); await hand.choose(2, 0, 4); await answers(hand); test(same(await hand.texts(), before), 'and they are pasted where that was asked for')
  } },
  { name: 'R01 words over a change of somebody else', async go(hand, test, picture) {
    await hand.choose(1, 0, 7); await hand.page.keyboard.type('Profit'); await hand.other([{ edit: 'setText', at: 'paragraph 1', text: 'Turnover', part: { from: 0, to: 7 } }]); await hand.page.waitForTimeout(1_000); await picture('overlap'); test(await hand.page.locator('dialog pre').textContent() === 'Profit', 'the words are kept'); test(await unfinished(hand) === 1, 'and are unfinished until somebody answers'); test((await hand.text(1)).startsWith('Turnover'), 'the change of the other person stays')
    await hand.button('Type it again'); await hand.saved(); test((await hand.text(1)).includes('Profit') && (await hand.text(1)).includes('Turnover'), `put in again they stand beside it (${await hand.text(1)})`); test(await unfinished(hand) === 0, 'and nothing is unfinished')
    await hand.click(2, 4); await hand.page.keyboard.type('zz'); await hand.other([{ edit: 'deleteBlocks', blocks: ['paragraph 2'] }]); await hand.page.waitForTimeout(200); await picture('paragraph-gone'); test(await hand.page.locator('dialog pre').textContent() === 'zz', 'words in a paragraph that is gone are kept too'); await hand.button('Type it again'); await hand.saved(); test((await hand.texts()).includes('zz'), 'and come back as a paragraph of their own')
  } },
]
