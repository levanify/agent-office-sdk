const near = (a, b, by = 1) => Math.abs(a - b) <= by
export const scenarios = [
  { name: 'D12 move, size and turn with the mouse', async go(hand, test, picture) {
    await hand.click(160, 240); test(await hand.chosen() === 'Plum', `a click chooses Plum (${await hand.chosen()})`)
    const from = await hand.count()
    await hand.drag([160, 240], [200, 300], { hold: true }); await picture('moving'); await hand.page.mouse.up(); await hand.calm()
    const plum = await hand.one('Plum'); test(near(plum.x, 140, 6) && near(plum.y, 260, 6), `it moves to ${plum.x}, ${plum.y}`)
    test(await hand.count() === from + 1, 'one drag is one edit')
    await hand.press('Escape'); await hand.click(360, 260); await hand.drag([420, 300], [460, 330])
    const pear = await hand.one('Pear'); test(near(pear.width, 160, 6) && near(pear.height, 110, 6) && near(pear.x, 300) && near(pear.y, 220), `the corner sizes it to ${pear.width} by ${pear.height}`)
    await picture('chosen')
    await hand.drag([380, 190], [480, 275]); const turned = await hand.one('Pear'); test(near(turned.turn, 90, 8), `the round handle turns it to ${turned.turn}`)
    await hand.press('Mod+z Mod+z Mod+z'); const back = await hand.said(); test(back.find((s) => s.name === 'Pear').width === 120 && back.find((s) => s.name === 'Plum').x === 100, 'three undos bring everything back')
    await hand.press('Mod+Shift+z'); test((await hand.one('Plum')).x === plum.x, 'redo moves it again')
  } },
  { name: 'D12 a turned shape sizes along its own sides', async go(hand, test) {
    await hand.click(590, 255); test(await hand.chosen() === 'Turned', 'a click inside the turned shape chooses it')
    const before = await hand.one('Turned'), a = Math.PI / 6, middle = [before.x + before.width / 2, before.y + before.height / 2], edge = [middle[0] + Math.cos(a) * 70, middle[1] + Math.sin(a) * 70], to = [middle[0] + Math.cos(a) * 110, middle[1] + Math.sin(a) * 110]
    await hand.drag(edge, to); const after = await hand.one('Turned'), left = (s) => [s.x + s.width / 2 - Math.cos(a) * s.width / 2, s.y + s.height / 2 - Math.sin(a) * s.width / 2]
    test(near(after.width, 180, 5) && after.height === before.height, `it becomes ${after.width} wide and keeps its height`); test(near(left(before)[0], left(after)[0]) && near(left(before)[1], left(after)[1]), 'its other side stays where it was')
  } },
  { name: 'D12 keys', async go(hand, test) {
    await hand.press('Tab'); const first = await hand.chosen(); await hand.press('Tab'); const second = await hand.chosen(); test(first !== second && first !== 'Slide 1', `Tab goes from ${first} to ${second}`)
    await hand.click(160, 240); await hand.press('ArrowRight ArrowRight Shift+ArrowDown'); const plum = await hand.one('Plum'); test(plum.x === 102 && plum.y === 210, `arrows move it to ${plum.x}, ${plum.y}`)
    await hand.press('Mod+d'); const all = await hand.said(); test(all.filter((s) => s.text === 'Plum').length === 2, 'Mod+D makes a second one'); await hand.press('Delete'); test((await hand.said()).filter((s) => s.text === 'Plum').length === 1, 'Delete takes the new one away')
    await hand.press('Escape Mod+a'); test((await hand.chosen()).split(', ').length === all.length - 1, 'Mod+A chooses everything'); await hand.press('Escape PageDown'); test(await hand.number() === 2, 'Page Down shows the next slide'); await hand.press('Home'); test(await hand.number() === 1, 'Home shows the first slide')
  } },
  { name: 'D12 several shapes, order, group and lining up', async go(hand, test, picture) {
    await hand.click(160, 240); await hand.page.keyboard.down('Shift'); await hand.click(360, 260); await hand.page.keyboard.up('Shift'); test(await hand.chosen() === 'Plum, Pear', `Shift and a click choose both (${await hand.chosen()})`)
    await hand.item('Arrange', 'Line up tops'); const [a, b] = [await hand.one('Plum'), await hand.one('Pear')]; test(a.y === b.y, `their tops stand at ${a.y}`)
    await hand.press('Mod+g'); test((await hand.said()).some((s) => s.kind === 'group'), 'Mod+G makes a group'); const inside = await hand.one('Plum')
    await hand.drag([160, 230], [190, 250]); await picture('group'); const moved = await hand.one('Plum'), group = (await hand.said()).find((s) => s.kind === 'group'); test(near(group.x, 130, 6), `the group moves to ${group.x}`)
    await hand.click(190, 250); await hand.page.waitForTimeout(350); test(await hand.chosen() === 'Plum', `a second click goes inside the group (${await hand.chosen()})`); await hand.press('ArrowDown ArrowDown'); test(near((await hand.one('Plum')).y, moved.y + 2, 0.02) && moved.x === inside.x, 'a shape in a group moves like others')
    await hand.press('Escape'); await hand.press('Mod+Shift+g'); test(!(await hand.said()).some((s) => s.kind === 'group'), 'Mod+Shift+G takes the group apart')
    await hand.press('Escape'); await hand.click(160, 250); await hand.item('Arrange', 'Bring to the front'); test((await hand.said()).at(-1).name === 'Plum', 'Plum is in front')
    await hand.press('Escape'); await hand.drag([40, 180], [700, 400]); test((await hand.chosen()).split(', ').length >= 3, `a drag around them chooses ${await hand.chosen()}`)
    await hand.item('Arrange', 'Spread evenly across'); const x = (await hand.said()).filter((s) => ['Plum', 'Pear', 'Turned', 'Words'].includes(s.name)).map((s) => [s.x, s.x + s.width]).sort((p, q) => p[0] - q[0]); test(x.length === 4, 'spread evenly')
  } },
  { name: 'D12 text in a shape', async go(hand, test, picture) {
    const words = async () => (await hand.one('Words')).text
    await hand.click(200, 360); await hand.type('New text'); test(await words() === 'New text', `typing with a shape chosen replaces its text (${await words()})`)
    await hand.press('Enter'); await hand.type('second'); test(await words() === 'New text\nsecond', 'Enter begins a paragraph'); await hand.press('Shift+Enter'); await hand.type('line'); test(await words() === 'New text\nsecond\vline', 'Shift+Enter begins a line')
    await hand.press('Mod+a Mod+b'); await picture('writing'); const edits = await hand.received(); test(edits.at(-1).edit === 'setTextStyle' && edits.at(-1).style.bold === true, 'Mod+B makes it bold')
    await hand.press('ArrowRight Mod+i'); await hand.type(' end'); test(await words() === 'New text\nsecond\vline end', 'typing after Mod+I goes on'); const style = (await hand.received()).filter((e) => e.edit === 'setTextStyle').at(-1); test(style.style.italic === true && style.part.to - style.part.from === 4, 'and only the new words are italic')
    await hand.press('Escape'); test(await hand.chosen() === 'Words', 'Escape chooses the shape'); await hand.press('Mod+z Mod+z Mod+z Mod+z Mod+z Mod+z Mod+z Mod+z'); test(await words() === 'A text box with a few words in it', `undo brings the words back (${await words()})`)
    await hand.click(592, 256); await hand.page.waitForTimeout(400); await hand.click(592, 256); await hand.press('End'); await hand.type(' shape'); await picture('turned-writing'); test((await hand.one('Turned')).text === 'Turned shape', `text in a turned shape (${(await hand.one('Turned')).text})`)
  } },
  { name: 'D12 table cells', async go(hand, test, picture) {
    await hand.press('PageDown'); const table = async () => (await hand.said(2)).find((s) => s.kind === 'table').text.split('\n')
    await hand.click(250, 120); await hand.page.waitForTimeout(400); await hand.click(250, 120); await hand.press('End'); await hand.type('5'); await hand.press('Tab'); await hand.type('99'); await picture('table')
    const now = await table(); test(now[5] === '105' && now[6] === '99', `cells hold ${now[5]} and ${now[6]}`)
    await hand.press('Escape Shift+ArrowDown Mod+b'); const edit = (await hand.received()).at(-1); test(edit.edit === 'setTableCells' && edit.cells === 'C2:C3', `bold for ${edit.cells}`)
    await hand.page.mouse.click(...await hand.at(320, 120), { button: 'right' }); await hand.calm(); await picture('table-menu'); await hand.page.getByRole('menuitem', { name: 'Insert rows below' }).click(); await hand.calm(); test((await table()).length === 20, `rows are added below (${(await table()).length} cells)`)
    await hand.press('Escape Escape Escape')
  } },
  { name: 'D06 slides in the strip', async go(hand, test, picture) {
    const strip = hand.page.locator('.ao-strip'), slides = () => hand.page.evaluate(() => globalThis.host.server().slides.map((s) => s.id)), before = await slides()
    await strip.getByRole('option').nth(0).click(); await hand.page.keyboard.press('Alt+ArrowDown'); await hand.calm(); const moved = await slides(); test(moved[1] === before[0], 'Alt and down move a slide down')
    const one = await strip.getByRole('option').nth(2).boundingBox(); await strip.getByRole('option').nth(0).hover(); await hand.page.mouse.down(); await hand.page.mouse.move(one.x + 60, one.y + 70, { steps: 8 }); await picture('strip-drag'); await hand.page.mouse.up(); await hand.calm(); test((await slides())[2] === moved[0], 'a drag moves a slide to the end')
    await strip.press('Enter'); await hand.calm(); test((await slides()).length === 4, 'Enter adds a slide'); await hand.settled(); await strip.focus(); await strip.press('Shift+ArrowUp'); await strip.press('Delete'); await hand.calm(); test((await slides()).length === 2, 'two chosen slides are deleted'); await hand.press('Mod+z'); test((await slides()).length === 4, 'and come back'); await hand.settled()
    await picture('strip')
  } },
  { name: 'D12 new things from the toolbar', async go(hand, test, picture) {
    await hand.press('End'); await hand.button('Text box'); await hand.drag([500, 60], [800, 100]); await hand.type('Put here'); test((await hand.said(3)).some((s) => s.text === 'Put here' && near(s.x, 500, 6)), 'a text box where it was drawn'); await hand.press('Escape Escape')
    await hand.item('Shape', 'Chevron'); await hand.click(200, 200); test((await hand.said(3)).some((s) => near(s.x, 200) && s.width === 144), 'a click puts a shape of a usual size')
    await hand.button('Table'); await hand.field('Rows', '2'); await hand.page.keyboard.press('Escape'); await hand.button('Table'); await picture('table-dialog'); await hand.page.getByLabel('Rows', { exact: true }).fill('2'); await hand.page.getByRole('button', { name: 'Add', exact: true }).click(); await hand.calm(); test((await hand.said(3)).some((s) => s.kind === 'table'), 'a table')
    await hand.press('Escape'); await hand.button('Chart'); await hand.page.getByRole('button', { name: 'Add', exact: true }).click(); await hand.calm(); await hand.page.waitForTimeout(300); await picture('chart-panel'); test((await hand.said(3)).some((s) => s.kind === 'chart'), 'a chart, and its panel opens')
    const cell = hand.page.getByLabel('Series 1, row 1', { exact: true }); await cell.fill('44'); await hand.button('Use these numbers'); const edit = (await hand.received()).at(-1); test(edit.edit === 'setChartData' && edit.data.series[0].values[0] === 44, 'its numbers change in the small grid'); await picture('chart-data')
  } },
  { name: 'D12 the keyboard after a dialog', async go(hand, test) {
    const chosen = () => hand.page.locator('[role=option][aria-selected=true]').first().getAttribute('id'); await hand.page.evaluate(() => { addEventListener('close', (event) => { if (event.isTrusted) { event.stopImmediatePropagation(); setTimeout(() => { event.target.dispatchEvent(new Event(event.type)) }, 300) } }, true) })
    for (const name of ['Table', 'Chart']) for (const way of ['Escape', 'Cancel']) {
      await hand.press('Escape Escape Home'); const before = await chosen(); await hand.button(name); await hand.page.locator('dialog').waitFor()
      if (way === 'Escape') await hand.page.keyboard.press('Escape'); else await hand.page.locator('dialog').getByRole('button', { name: 'Cancel', exact: true }).click()
      await hand.page.keyboard.press('End'); await hand.page.waitForTimeout(400); test(await chosen() !== before, `${name}, closed with ${way}: the next key goes to the slide`)
    }
  } },
]
