const near = (a, b, by = 1) => Math.abs(a - b) <= by
export const scenarios = [
  { name: 'W01 typing, new paragraphs and undo', async go(hand, test, picture) {
    await hand.click(1, 7); await hand.type(' really'); test(await hand.text(1) === 'Revenue really grew in the second quarter', `words come where the caret is (${await hand.text(1)})`)
    await hand.press('End Enter'); await hand.type('Costs rose'); await hand.press('Enter'); await hand.type('A third'); const now = await hand.texts(); test(now[1] === 'Costs rose' && now[2] === 'A third', 'Enter begins a new paragraph')
    await hand.press('Home Backspace'); test(await hand.text(2) === 'Costs roseA third', 'Backspace at the start joins two paragraphs'); await hand.press('Enter'); await hand.press('Home Backspace Backspace'); test(await hand.text(2) === 'Costs rosA third', 'and takes the letter before'); await picture('typed')
    for (let i = 0; i < 14 && await hand.text(1) !== 'Revenue grew in the second quarter'; i++) await hand.press('Mod+z')
    test(await hand.text(1) === 'Revenue grew in the second quarter' && await hand.text(2) === 'Contents', 'undo brings everything back'); await hand.press('Mod+Shift+z'); test(await hand.text(1) !== 'Revenue grew in the second quarter', 'and redo does it again')
  } },
  { name: 'W01 emoji, accents and typing over a choice', async go(hand, test) {
    await hand.click(1, 0); await hand.page.keyboard.insertText('e\u0301\u{1F469}\u200D\u{1F680}'); await hand.saved(); test((await hand.text(1)).startsWith('e\u0301\u{1F469}\u200D\u{1F680}Revenue'), 'they come in'); await hand.press('Backspace'); test((await hand.text(1)).startsWith('e\u0301Revenue'), 'one Backspace takes a whole sign'); await hand.press('Backspace'); test((await hand.text(1)).startsWith('eRevenue'), 'an accent of its own goes first, as in Chrome'); await hand.press('Backspace')
    await hand.choose(1, 8, 12); await hand.type('rose'); test(await hand.text(1) === 'Revenue rose in the second quarter', 'typing takes the place of chosen words'); const [x, y] = await hand.at(1, 2); await hand.page.mouse.dblclick(x, y); await hand.calm(); await hand.type('Profit'); test(await hand.text(1) === 'Profit rose in the second quarter', 'a double-click chooses a word')
  } },
  { name: 'W01 looks of text', async go(hand, test, picture) {
    await hand.choose(1, 0, 7); await hand.press('Mod+b'); await hand.button('Italic', false); let last = await hand.last(); test(last.edit === 'setTextStyle' && last.style.italic === true, 'bold and italic'); test(await hand.page.getByRole('button', { name: /^Bold/ }).first().getAttribute('aria-pressed') === 'true', 'the toolbar shows what is on')
    await hand.pick('Font size', '18'); await hand.pick('Font', 'Georgia'); await hand.item('More looks of text', 'Strike through'); last = await hand.last(); test(last.style.strike === true, 'size, font and strike'); await picture('looks')
    await hand.press('ArrowRight'); await hand.press('Mod+b'); await hand.type('!'); await hand.press('Mod+b'); test((await hand.text(1)).startsWith('Revenue!'), 'a look that is turned on without a choice is for what comes next')
    await hand.pick('Style', 'Heading 2'); last = await hand.last(); test(last.edit === 'setParagraphStyle' && last.named === 'Heading 2', 'a named style'); await hand.item('Align text', 'Centre'); test((await hand.last()).style.align === 'centre', 'alignment'); await picture('heading')
    await hand.choose(1, 2, 6); await hand.item('Highlight', 'Yellow'); await hand.item('More looks of text', /Clear the look/); await picture('cleared')
  } },
  { name: 'W02 lists', async go(hand, test, picture) {
    await hand.click(1, 34); await hand.press('Enter'); await hand.type('one'); await hand.button('Bullets', false); await hand.press('Enter'); await hand.type('two'); await hand.press('Enter Tab'); await hand.type('deeper'); await picture('bullets')
    const own = await hand.page.evaluate(() => globalThis.host.server().paragraphs.slice(1, 4).map((p) => globalThis.host.server().label(p.attributes.k)?.text ?? '')); test(own.every((l) => l !== ''), `three have a sign (${JSON.stringify(own)})`)
    await hand.press('Enter Enter'); await hand.press('Enter'); await hand.press('Enter'); await hand.type('plain'); await hand.button('Numbers', false); await picture('numbers'); await hand.press('Home Backspace'); await hand.calm(); test((await hand.texts()).includes('plain'), 'Backspace at the start takes the sign and not the text')
  } },
  { name: 'W03 a table by hand', async go(hand, test, picture) {
    await hand.click(1, 34); await hand.press('Enter'); await hand.item('Insert', 'Table'); await hand.page.getByRole('textbox', { name: 'Rows' }).fill('2'); await hand.page.getByRole('textbox', { name: 'Columns' }).fill('3'); await picture('table-dialog'); await hand.button('Add'); test((await hand.last()).edit.startsWith('insertBlocks') || (await hand.last()).edit === 'addTable', `a table (${(await hand.last()).edit})`)
    for (const word of ['a', 'b', 'c', 'd', 'e', 'f']) { await hand.type(word); await hand.press('Tab') }
    await hand.type('new row'); const texts = await hand.texts(); test(['a', 'b', 'c', 'd', 'e', 'f', 'new row'].every((w) => texts.includes(w)), 'Tab goes to the next cell, and makes a row at the end'); await picture('table')
    const own = async () => { const now = await hand.texts(); return now.slice(now.indexOf('a'), now.indexOf('Contents')).join('|') }
    await hand.item('Table', 'Delete rows'); test(await own() === 'a|b|c|d|e|f|', `the row with the caret goes (${await own()})`); await hand.click(texts.indexOf('d') + 1, 0); await hand.item('Table', 'Insert rows above'); test(await own() === 'a|b|c||||d|e|f|', `a row above (${await own()})`)
    await hand.click((await hand.texts()).indexOf('b') + 1, 0); await hand.item('Table', 'Insert columns right'); test(await own() === 'a|b||c|||||d|e||f|', `a column right of the caret (${await own()})`); await hand.click((await hand.texts()).indexOf('e') + 1, 0); await hand.item('Table', 'Delete columns'); test(await own() === 'a||c||||d||f|', `the column with the caret goes (${await own()})`)
    const at = texts.indexOf('a') + 1; await hand.choose(at, 0, 1, at + 1); await hand.item('Table', 'Merge or split cells'); test((await hand.last()).edit === 'mergeTableCells' || (await hand.last()).edit === 'mergeCells', `two cells are one (${(await hand.last()).edit})`); await picture('merged')
    await hand.item('Table', /^Table/); await hand.pick('Text stands', 'middle'); test((await hand.last()).edit === 'setTableCells', 'the panel changes cells'); await picture('table-panel')
  } },
  { name: 'W03 a column is made wider with the mouse', async go(hand, test, picture) {
    const texts = await hand.texts(), at = texts.indexOf('USD million') + 1, [x, y] = await hand.at(at, 0), right = (await hand.at(at + 1, 0))[0], from = await hand.count(); let border
    for (let i = x; i < right; i += 2) { await hand.page.mouse.move(i, y); if (await hand.page.evaluate(() => document.querySelector('.ao-doc-scroll').style.cursor) === 'col-resize') { border = i; break } }
    test(border !== undefined, 'the pointer says that the border moves'); if (border === undefined) return
    await hand.drag([border + 1, y], [border - 60, y]); await picture('wider'); const last = await hand.last(); test(await hand.count() === from + 1 && last.edit === 'setTableLayout', `one edit sets the widths (${JSON.stringify(last.columnWidths)})`)
  } },
  { name: 'W04 breaks and sections', async go(hand, test, picture) {
    await hand.click(1, 7); await hand.item('Insert', 'Page break'); await hand.calm(); test(await hand.page.locator('.ao-page-number').textContent().then((t) => t.includes('of 2')), 'the rest is on page 2'); await picture('break'); const at = (await hand.texts()).indexOf('Outlook') + 1
    await hand.page.evaluate(() => { document.querySelector('.ao-doc-scroll').scrollTop = 1400 }); await hand.settled(); await hand.click(at, 0); await hand.item('Insert', 'Section break'); await hand.button('Begin'); await hand.calm(); await hand.item('Layout', 'Page and sections'); test(await hand.shown('Section 2 of 2'), 'two sections'); await hand.pick('Direction', 'landscape'); await hand.field('Left', '40'); await picture('section'); const last = await hand.last(); test(last.edit === 'setSection' && last.margins.left === 40, 'paper and margins')
  } },
  { name: 'W05 header, footer and page numbers', async go(hand, test, picture) {
    await hand.item('Layout', 'Header, footer and page numbers'); await hand.button('Write one'); await hand.type('Draft for the board'); await hand.calm(); await picture('header'); const header = await hand.page.evaluate(() => { const doc = globalThis.host.server(); return doc.paths.filter((p) => /header/.test(p)).map((p) => JSON.stringify(doc.tree(p))).join('') })
    test(header.includes('Draft for the board'), 'words in the header'); test(await hand.page.getByRole('button', { name: 'Back to the text' }).isVisible(), 'the page says where you write'); await hand.button('Back to the text'); await hand.type('X'); test((await hand.texts()).some((t) => t.startsWith('X')), 'and back in the text')
    await hand.pick('Numbers look like', 'i'); test((await hand.last()).edit === 'setPageNumbers', 'another kind of number'); await hand.page.getByRole('button', { name: 'Page 1 of 9' }).last().click(); await hand.calm(); test((await hand.last()).edit === 'setHeaderFooter', 'a page number in the footer'); await picture('footer')
  } },
  { name: 'W06 contents and the outline', async go(hand, test, picture) {
    const at = (await hand.texts()).lastIndexOf('Results') + 1; await hand.click(at, 7); await hand.type(' of the year'); await hand.item('Layout', 'Update the table of contents'); await hand.calm(); test((await hand.texts()).filter((t) => t.startsWith('Results of the year')).length === 2, 'the contents have the new words')
    await hand.button('Outline'); await picture('outline'); await hand.page.locator('.ao-outline-line', { hasText: 'Outlook' }).getByRole('button', { name: 'Move this part up' }).click({ force: true }); await hand.calm(); const texts = await hand.texts(); test(texts.lastIndexOf('Outlook') < texts.lastIndexOf('Results of the year'), 'a part moves with all that is in it'); test((await hand.last()).edit === 'moveBlocks', 'in one edit')
  } },
  { name: 'H01 a chart is added, changed, duplicated and deleted', async go(hand, test, picture) {
    await hand.click(1, 34); await hand.item('Insert', 'Chart'); await hand.page.getByRole('textbox', { name: 'Title' }).last().fill('Sales by year'); await hand.page.locator('dialog').getByRole('button', { name: 'Add', exact: true }).click(); await hand.settled(); await picture('chart'); test((await hand.last()).edit === 'addChart', 'it is in the document'); test(await hand.page.locator('.ao-doc-over[data-picture="yes"]').count() === 1, 'and chosen, with its panel open')
    await hand.pick('Kind', 'line'); test((await hand.last()).edit === 'setSeries', 'its kind changes'); const cell = hand.page.locator('.ao-chart-grid tbody tr').first().locator('input').nth(1); await cell.fill('22'); await hand.button('Use these numbers'); const said = await hand.last(); test(said.edit === 'setChartData' && JSON.stringify(said.data).includes('22'), 'and its numbers'); await hand.field('Title', 'Sales'); test((await hand.last()).edit === 'setChartText', 'and its title'); await hand.settled(); await picture('chart-changed')
    const charts = async () => (await hand.texts()).filter((t) => t === '\uFFFC').length, before = await charts(); await hand.button('Duplicate'); await hand.settled(); test(await charts() === before + 1, 'a copy stands below it'); await hand.button('Delete'); await hand.settled(); test((await hand.texts()).filter((t) => t === '\uFFFC').length === before, 'and can be deleted')
  } },
  { name: 'W07 propose formatting', async go(hand, test, picture) {
    await hand.choose(1, 0, 7)
    await hand.item('Review', 'Tracked changes')
    await hand.button('Suggest italics')
    await hand.calm()
    test((await hand.last()).tracked === true, 'formatting is proposed for review')
    await picture('format-proposed')
    await hand.button('Accept all')
    await hand.calm()
    test((await hand.last()).edit === 'reviewChanges', 'the reviewer can accept it')
  } },
  { name: 'W07 suggest replacement and reverse', async go(hand, test, picture) {
    const before = await hand.texts()
    await hand.choose(1, 0, 7)
    await hand.item('Review', 'Tracked changes')
    await hand.page.getByRole('textbox', { name: 'Replacement text' }).fill('Revised')
    await hand.button('Suggest replacement')
    await hand.calm()
    test((await hand.texts())[0].startsWith('Revised'), 'proposed text appears in the paragraph')
    await picture('tracked')
    await hand.button('Refuse all')
    await hand.calm()
    test((await hand.texts())[0] === before[0], 'rejecting the replacement restores the paragraph')
  } },
  { name: 'W01 publication citation', async go(hand, test, picture) {
    await hand.click(1, 7)
    await hand.item('Insert', 'Publication citation')
    for (const [name, value] of [['Source key', 'report'], ['Author', 'K. Lee'], ['Year', '2026'], ['Publication title', 'Regional results']]) await hand.page.getByRole('textbox', { name, exact: true }).fill(value)
    await picture('citation')
    await hand.button('Save citation')
    test((await hand.last()).edit === 'setBibliographySource', 'cites a publication in the selected paragraph')
  } },
  { name: 'W09 footnote, caption and reference', async go(hand, test, picture) {
    await hand.click(1, 12); await hand.item('Insert', 'Footnote'); await hand.page.getByRole('textbox', { name: 'What it says' }).fill('Before tax'); await hand.button('Add'); test((await hand.last()).edit === 'addFootnote', 'a footnote'); await hand.item('Insert', 'Caption'); await hand.page.getByRole('textbox', { name: 'What it says' }).fill('Sales by segment'); await hand.button('Add'); test((await hand.texts()).some((t) => t.includes('Sales by segment')), 'a caption')
    await hand.click(1, 7); await hand.item('Insert', 'Reference'); await picture('reference'); await hand.button('Add'); test((await hand.last()).edit === 'addReference', 'a reference'); await hand.item('Review', 'Footnotes'); await picture('notes'); const box = hand.page.getByRole('textbox', { name: 'Footnote 1' }); await box.fill('Before all taxes'); await hand.page.locator('.ao-thread').first().getByRole('button', { name: 'Save' }).click(); await hand.calm(); test((await hand.last()).edit === 'setFootnote', 'a footnote is changed in the panel')
  } },
  { name: 'W01 a web link', async go(hand, test, picture) {
    await hand.choose(1, 0, 7); await hand.press('Mod+k'); await hand.page.getByRole('textbox').locator('visible=true').first().fill('example.com'); await picture('link'); await hand.button('Save'); const last = await hand.last(); test(last.edit === 'setHyperlink' && last.address === 'https://example.com' || last.to === 'https://example.com', `the address is whole (${JSON.stringify(last)})`)
    await hand.choose(1, 0, 7); await hand.press('Mod+k'); await hand.button('Remove the link'); test((await hand.last()).edit === 'setHyperlink', 'and is taken away')
  } },
  { name: 'W01 find and replace', async go(hand, test, picture) {
    await hand.press('Mod+f'); const box = hand.page.getByRole('textbox', { name: 'Find', exact: true }); await box.fill('second'); await box.press('Enter'); await hand.settled(); await picture('find'); test(await hand.page.locator('.ao-jump mark').count() >= 2, 'the places are listed'); await hand.page.getByRole('textbox', { name: /Replace with/ }).fill('third'); await hand.button('Replace all'); const texts = await hand.texts(); test(!texts.some((t) => t.includes('second')) && texts.some((t) => t.includes('third')), 'all are replaced'); test((await hand.last()).edit === 'replaceText', 'in one edit')
  } },
  { name: 'W07 tracked changes', open: 'tracked', async go(hand, test, picture) {
    await hand.item('Review', 'Tracked changes'); await picture('changes'); const rows = hand.page.locator('.ao-thread'), many = await rows.count(); test(many > 3, `${many} changes are listed`); await rows.first().getByRole('button', { name: 'Accept' }).click(); await hand.calm(); test((await hand.last()).edit === 'reviewChanges', `one is accepted (${(await hand.last()).edit})`); await rows.first().getByRole('button', { name: 'Refuse' }).click(); await hand.calm(); test(await rows.count() < many, 'and one refused'); await hand.button('Accept all'); await hand.calm(); test(await rows.count() === 0, 'then all the others'); await picture('accepted')
  } },
  { name: 'W01 comments and sources', async go(hand, test, picture) {
    await hand.page.locator('.ao-margin-mark').first().click(); await hand.calm(); test(await hand.shown('Is this the number after the audit?'), 'the sign in the margin opens the comment'); await picture('comments'); await hand.page.getByRole('textbox', { name: /Answer|Reply/ }).first().fill('Yes'); await hand.page.locator('.ao-thread').first().getByRole('button', { name: /Answer|Reply/ }).click(); await hand.calm(); test((await hand.last()).edit === 'replyToComment', 'an answer')
    await hand.choose(1, 0, 7); await hand.page.getByRole('textbox', { name: 'Write a comment' }).fill('Which one?'); await hand.button('Comment'); const last = await hand.last(); test(last.edit === 'addComment' && /:0-7:/.test(last.at), `a comment on words (${last.at})`)
    await hand.item('Review', 'Source of this'); await hand.page.getByRole('textbox', { name: 'Web page' }).fill('example.com/report'); await hand.button('Save'); test((await hand.last()).edit === 'citeSource', 'a source'); await picture('sources'); await hand.item('Review', 'Linked numbers'); await picture('links'); await hand.item('Review', 'Check the document'); await picture('checks')
  } },
  { name: 'W01 a picture is chosen, sized and described', async go(hand, test, picture) {
    await hand.page.evaluate(() => { document.querySelector('.ao-doc-scroll').scrollTop = 300 }); await hand.settled(); const at = (await hand.texts()).findIndex((t) => t === '\uFFFC') + 1, [x, y] = await hand.at(at, 0); await hand.page.mouse.click(x + 3, y); await hand.calm(); await picture('picture'); test(await hand.page.locator('.ao-doc-over[data-picture="yes"]').count() === 1, 'a click chooses it')
    await hand.page.mouse.click(x + 3, y, { button: 'right' }); await hand.calm(); await picture('picture-menu'); await hand.page.getByRole('menuitem', { name: /^Picture/ }).locator('visible=true').first().click(); await hand.calm(); await hand.field('Width', '150'); let last = await hand.last(); test(last.edit === 'setPosition' && last.width === 150, 'a width'); await hand.field('Left', '25'); last = await hand.last(); test(last.edit === 'cropPicture' && near(last.left, 0.25, 0.001), 'an edge cut off'); await picture('picture-panel')
    await hand.page.getByRole('textbox', { name: 'Description' }).fill('The sign of the company'); await hand.button('Save'); test((await hand.last()).description === 'The sign of the company', 'a description')
  } },
  { name: 'W01 named styles', async go(hand, test, picture) {
    const at = (await hand.texts()).lastIndexOf('Summary') + 1; await hand.click(at, 0); await hand.item('Layout', 'Styles'); await picture('styles'); await hand.page.getByRole('region', { name: /everywhere/ }).getByRole('textbox', { name: /^Size/ }).fill('30'); await hand.page.keyboard.press('Enter'); await hand.calm(); test((await hand.last()).edit === 'setNamedStyle', 'every heading changes at once'); await hand.page.getByRole('textbox', { name: 'Name' }).fill('Big words'); await hand.button('Make the style'); test((await hand.last()).named === 'Big words', 'a new style from the text'); await hand.item('Layout', 'Paragraph'); await hand.field('Before', '30'); test((await hand.last()).style.spaceBefore === 30, 'space before a paragraph'); await picture('paragraph')
  } },
  { name: 'W01 copy and paste', async go(hand, test, picture) {
    await hand.choose(1, 0, 34); await hand.press('Mod+b'); await hand.press('Mod+c ArrowRight Enter Mod+v'); await hand.calm(); test(await hand.text(2) === 'Revenue grew in the second quarter', 'a line is copied'); await picture('pasted'); const look = await hand.page.evaluate(() => JSON.stringify(globalThis.host.server().paragraphs[1])); test(look.includes('"w:b"'), 'with its look')
    await hand.page.evaluate(async () => { await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob(['<h2>Plan</h2><p>With <b>bold</b> words</p><ul><li>first</li><li>second</li></ul><table><tr><td>x</td><td>1</td></tr></table>'], { type: 'text/html' }), 'text/plain': new Blob(['Plan'], { type: 'text/plain' }) })]) }); await hand.press('Enter Mod+v'); await hand.calm(); await picture('pasted-html'); const texts = await hand.texts(); test(['Plan', 'With bold words', 'first', 'second', 'x'].every((t) => texts.includes(t)), 'a page from the web keeps headings, lists and tables')
  } },
  { name: 'W01 the keyboard after a dialog', async go(hand, test) {
    await hand.page.evaluate(() => { addEventListener('close', (event) => { if (event.isTrusted) { event.stopImmediatePropagation(); setTimeout(() => { event.target.dispatchEvent(new Event(event.type)) }, 300) } }, true) })
    for (const [name, way] of [['Table', 'Escape'], ['Table', 'Cancel'], ['Chart', 'Escape'], ['Chart', 'Cancel']]) {
      await hand.click(1, 4); await hand.press('Home'); const before = await hand.text(1); await hand.item('Insert', name); await hand.page.locator('dialog').waitFor()
      if (way === 'Escape') await hand.page.keyboard.press('Escape'); else await hand.page.locator('dialog').getByRole('button', { name: 'Cancel', exact: true }).click()
      await hand.page.keyboard.type('New '); await hand.saved(); await hand.page.waitForTimeout(400); test(await hand.text(1) === `New ${before}`, `${name}, closed with ${way}: words typed at once go into the text`)
    }
  } },
]
