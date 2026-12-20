export const panelScenarios = [
  { name: 'D08 place and look as numbers', async go(hand, test, picture) {
    await hand.click(160, 240); await hand.press('Mod+1'); await picture('format-shape'); await hand.field('Width cm', '5'); const wide = (await hand.one('Plum')).width; test(Math.abs(wide - 5 * 72 / 2.54) < 0.1, `5 cm is ${wide} points`)
    await hand.field('Turned °', '15'); test((await hand.one('Plum')).turn === 15, 'turned by a number'); await hand.page.getByRole('combobox', { name: 'Line style', exact: true }).selectOption('dashed'); await hand.calm(); await hand.page.getByLabel('Shadow').check(); await hand.calm(); await picture('format-look')
    await hand.page.getByRole('button', { name: 'Fill colour' }).first().click(); await picture('colours'); await hand.page.locator('.ao-colour:visible').nth(6).click(); await hand.calm(); const edit = (await hand.received()).at(-1); test(edit.edit === 'setShapeStyle' && edit.look.fill?.theme !== undefined, `a theme colour stays one (${JSON.stringify(edit.look)})`)
    await hand.press('Escape'); await hand.click(900, 520); await hand.calm(); await picture('format-slide')
  } },
  { name: 'D06 slide settings', async go(hand, test, picture) {
    await hand.press('Mod+1'); const layouts = await hand.page.getByRole('combobox', { name: 'Layout', exact: true }).locator('option').allTextContents(); await hand.page.getByRole('combobox', { name: 'Layout', exact: true }).selectOption(layouts.find((l) => /two/i.test(l)) ?? layouts[2]); await hand.calm(); test((await hand.received()).at(-1).edit === 'setSlide', `another layout of ${layouts.length}`)
    await hand.page.getByLabel('Slide number', { exact: true }).check(); await hand.calm(); await hand.field('Text', 'Draft for the board'); await hand.button('Use on every slide'); test((await hand.said(3)).some((s) => s.text === 'Draft for the board'), 'a footer on every slide'); await hand.page.getByLabel('Leave out when presenting').check(); await hand.calm()
    await hand.button('Begin a section here'); await hand.page.getByLabel('Name', { exact: true }).fill('Opening'); await hand.button('Begin'); await picture('slide-panel'); test(await hand.page.locator('.ao-strip-section').first().textContent() !== '', 'a section stands in the strip')
    const notes = hand.page.getByLabel('Notes for the speaker'); await notes.fill('Say hello'); await notes.blur(); await hand.calm(); test((await hand.received()).at(-1).edit === 'setNotes', 'notes are saved')
  } },
  { name: 'D09 table panel', async go(hand, test, picture) {
    await hand.press('PageDown'); await hand.click(250, 120); await hand.press('Mod+1'); await hand.page.getByLabel('Total row').check(); await hand.calm(); await hand.page.getByRole('combobox', { name: 'Style', exact: true }).selectOption('Light Style 2 - Accent 3'); await hand.calm(); await picture('table-panel'); const edits = await hand.received(); test(edits.at(-1).edit === 'setTableLayout' && edits.at(-2).totalRow === true, 'a style and a total row')
    await hand.click(250, 120); await hand.press('Escape'); await hand.field('Column width cm', '6'); test((await hand.received()).at(-1).columnWidths !== undefined, 'a column width as a number'); await hand.press('Escape Escape'); await hand.click(150, 80); const before = (await hand.said(2)).find((s) => s.kind === 'table'); await hand.drag([700, 160], [740, 160]); test(before !== undefined, 'the table is there')
  } },
  { name: 'L08 comments, sources, find and the check', async go(hand, test, picture) {
    await hand.click(160, 240); await hand.press('Mod+Alt+m'); const box = hand.page.getByLabel('Write a comment'); await box.fill('Where is this from?'); await hand.button('Comment'); await hand.page.getByLabel('Reply').fill('From the report'); await hand.button('Reply'); await picture('comments'); await hand.button('Close this discussion'); test((await hand.received()).map((e) => e.edit).join() === 'addComment,replyToComment,resolveComment', 'comment, reply, close')
    await hand.press('Escape'); await hand.click(160, 240); await hand.item('Links, sources and checks', 'Source of this'); await hand.page.getByLabel('Web page').fill('example.com/report'); await hand.button('Save'); await picture('sources'); test((await hand.received()).at(-1).web === 'https://example.com/report', 'a source')
    await hand.press('Mod+f'); await hand.page.getByLabel('Find', { exact: true }).fill('P'); await hand.page.getByLabel('Find', { exact: true }).press('Enter'); await hand.calm(); await picture('find'); await hand.page.getByLabel('Match capital letters').check(); await hand.page.getByLabel('Find', { exact: true }).fill('Pear'); await hand.page.getByLabel('Replace with').fill('Apple'); await hand.button('Replace all'); test((await hand.one('Pear')).text === 'Apple', 'words are replaced')
    await hand.button('Close'); await hand.item('Links, sources and checks', 'Check the deck'); await hand.button('Check the deck'); await hand.page.waitForTimeout(400); await picture('checks'); test(await hand.page.getByText(/Numbers without a source/).isVisible(), 'the check finds numbers without a source')
  } },
  { name: 'D12 copy, cut and paste', async go(hand, test, picture) {
    await hand.click(160, 240); await hand.press('Mod+c PageDown PageDown Mod+v'); test((await hand.said(3)).some((s) => s.text === 'Plum' && s.x === 100), 'a shape is pasted at the same place on another slide'); await hand.press('Mod+x'); test((await hand.said(3)).some((s) => s.text === 'Plum'), 'a cut waits until it is pasted'); await hand.press('PageUp Mod+v'); await hand.calm()
    test((await hand.said(2)).some((s) => s.text === 'Plum') && !(await hand.said(3)).some((s) => s.text === 'Plum'), 'then it moves')
    await hand.page.evaluate(() => navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob(['<table><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>'], { type: 'text/html' }), 'text/plain': new Blob(['a\tb\n1\t2'], { type: 'text/plain' }) })])); await hand.press('End Escape Mod+v'); test((await hand.said(3)).some((s) => s.kind === 'table' && s.text === 'a\nb\n1\n2'), 'cells from elsewhere become a table'); await picture('pasted')
    await hand.page.evaluate(() => navigator.clipboard.writeText('Two\nlines')); await hand.press('Escape Mod+v'); test((await hand.said(3)).some((s) => s.text === 'Two\nlines'), 'text becomes a text box')
  } },
  { name: 'D12 charts in the panel', async go(hand, test, picture) {
    await hand.press('PageDown'); await hand.page.mouse.dblclick(...await hand.at(300, 350)); await hand.calm(); test(await hand.page.getByRole('complementary', { name: 'Chart' }).isVisible(), 'a double click opens the chart panel'); const last = async () => (await hand.received()).at(-1)
    for (const kind of ['bar', 'line', 'pie', 'column']) { await hand.page.getByRole('combobox', { name: 'Kind', exact: true }).selectOption(kind); await hand.calm(); const e = await last(); test(e.edit === 'setSeries' && e.kind === kind, `kind ${kind}`); await picture(`chart-${kind}`) }
    await hand.field('Title', 'Fruit sold'); if (await hand.page.locator('dialog').count() === 0) { await hand.page.getByRole('combobox', { name: 'Legend', exact: true }).selectOption('right'); await hand.calm(); test((await last()).legend === 'right', 'legend'); await hand.field('Least', '2'); test((await last()).least === 2, 'axis') }
    const more = hand.page.getByLabel('2024', { exact: true }); test(await more.count() === 0, 'no finance parts for a plain chart'); await hand.button('Add a series'); await hand.page.getByLabel('Series 3, row 1', { exact: true }).fill('5'); await hand.button('Use these numbers'); test((await last()).data.series.length === 3, 'a new series')
    await hand.button('Delete the series'); test((await last()).edit === 'removeSeries', 'a series goes'); await picture('chart-end')
  } },
  { name: 'D12 timed presentation', async go(hand, test, picture) {
    const page = hand.page
    await hand.press('Mod+1')
    await hand.field('Advance after seconds', '2.5')
    const effect = page.getByRole('combobox', { name: 'Transition', exact: true })
    await effect.selectOption('fade')
    await hand.calm()
    test((await hand.received()).at(-1).transition === 'fade', 'native fade on the first slide')
    await page.getByRole('combobox', { name: 'Transition speed', exact: true }).selectOption('slow')
    await hand.calm()
    await hand.press('Escape')
    const opened = page.context().waitForEvent('page', { timeout: 5000 })
    await hand.button('Presenter view')
    const audience = await opened
    await audience.emulateMedia({ reducedMotion: 'reduce' })
    await hand.button('Play timings')
    await hand.button('Pause playback')
    await picture('paused')
    await page.waitForTimeout(2700)
    test(await audience.getByLabel('Slide 1', { exact: true }).isVisible(), 'pause holds the first slide past its original deadline')
    await hand.button('Resume playback')
    await audience.getByLabel('Slide 2', { exact: true }).waitFor({ timeout: 6000 })
    await hand.button('Previous slide')
    test(await audience.locator('canvas').evaluate((node) => node.getAnimations().length === 0), 'reduced motion skips the native fade')
    await hand.button('Loop visible slides')
    await hand.button('Next slide')
    await page.waitForTimeout(2700)
    test(await audience.getByLabel('Slide 2', { exact: true }).isVisible(), 'manual navigation interrupts automatic advancement')
    await audience.emulateMedia({ reducedMotion: 'no-preference' })
    await hand.button('Previous slide')
    await audience.getByLabel('Slide 1', { exact: true }).waitFor()
    test(await audience.locator('canvas').evaluate((node) => node.getAnimations().some((a) => a.effect?.getTiming().duration === 1000)), 'slow transitions animate with motion enabled')
    await hand.button('End show')
  } },
  { name: 'D12 private presenter', async go(hand, test, picture) {
    const page = hand.page, notes = page.getByLabel('Notes for the speaker')
    await notes.fill('Private reminder for sales')
    await notes.blur()
    await hand.calm()
    const opened = page.context().waitForEvent('page', { timeout: 5000 })
    await hand.button('Presenter view')
    const audience = await opened
    await page.getByText('Private reminder for sales', { exact: true }).last().waitFor()
    await audience.getByLabel('Slide 1', { exact: true }).waitFor()
    test(!(await audience.locator('body').innerText()).includes('Private reminder'), 'the audience receives no notes')
    await picture('private')
    await hand.button('Allow my agents to control this show')
    await page.getByRole('button', { name: 'Show slide', exact: true }).waitFor({ timeout: 6000 })
    test(await audience.locator('canvas').isHidden(), 'only after authorization a remote command can blank the screen')
    await hand.button('Stop agent control')
    await hand.button('Show slide')
    await hand.button('Draw on slide')
    await audience.mouse.move(340, 250)
    await audience.mouse.down()
    await audience.mouse.move(600, 400, { steps: 6 })
    await audience.mouse.up()
    test(await audience.locator('svg polyline').count() === 1, 'the audience sees one temporary ink stroke')
    await hand.button('Erase ink')
    test(await audience.locator('svg polyline').count() === 0, 'clearing removes the stroke')
    await hand.button('Laser pointer')
    await audience.mouse.move(420, 225)
    await audience.locator('svg circle').waitFor({ state: 'visible', timeout: 3_000 })
    test(await audience.locator('svg circle').count() === 1, 'the audience sees the laser')
    await audience.locator('svg circle').waitFor({ state: 'hidden', timeout: 4_000 })
    await hand.button('Stop pointing')
    await hand.button('Pause timer')
    const time = await page.getByLabel('Elapsed time').textContent()
    await hand.button('Next slide')
    await audience.getByLabel('Slide 2', { exact: true }).waitFor()
    await audience.keyboard.press('ArrowLeft')
    await audience.getByLabel('Slide 1', { exact: true }).waitFor()
    await hand.button('Black screen')
    test(await audience.locator('canvas').isHidden(), 'blanking hides the audience canvas')
    await page.waitForTimeout(1100)
    test(await page.getByLabel('Elapsed time').textContent() === time, 'paused time is unchanged')
    await hand.button('Resume timer')
    await hand.button('Show slide')
    test(await audience.locator('canvas').isVisible(), 'the audience can see the current slide again')
    const done = audience.waitForEvent('close')
    await hand.button('End show')
    await done
    test(await page.getByLabel('Elapsed time').count() === 0, 'ending the show closes both views')
  } },
  { name: 'D12 presenting', async go(hand, test, picture) {
    await hand.press('Mod+Enter'); await hand.page.waitForTimeout(500); await picture('present'); test(await hand.page.evaluate(() => document.fullscreenElement !== null), 'it fills the screen'); const at = () => hand.page.locator('.ao-present').getAttribute('aria-label')
    await hand.page.keyboard.press(' '); await hand.page.waitForTimeout(200); test(await at() === 'Slide 2', 'space goes on'); await picture('present-2'); await hand.page.keyboard.press('ArrowLeft'); test(await at() === 'Slide 1', 'left goes back'); await hand.page.keyboard.press('End'); test(await at() === 'Slide 3', 'End'); await hand.page.keyboard.press('ArrowRight'); test(await at() === 'End of the slides', 'then the end'); await hand.page.keyboard.press('ArrowLeft'); await hand.page.keyboard.press('b'); await hand.page.keyboard.press('b'); await hand.page.keyboard.press('Escape'); await hand.page.waitForTimeout(400); test(await hand.page.locator('.ao-present').count() === 0 && await hand.number() === 3, 'Escape leaves at the slide that was shown')
  } },
]
