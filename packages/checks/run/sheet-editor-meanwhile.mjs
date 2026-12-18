// What somebody began a moment ago, while another person changes the file: every case ends at the cell that was meant, or with a question.
export function meanwhileChecks({ test, open, mod }) {
  const seed = (page, cells) => page.evaluate((all) => { globalThis.host.other(all.map(([at, value]) => ({ edit: 'setCells', at, values: [[value]] }))) }, cells)
  const other = (page, ...edits) => page.evaluate((all) => { globalThis.host.other(all) }, edits)
  const settled = async (page) => { await page.waitForFunction(() => globalThis.host.view().waiting === 0); await page.waitForTimeout(120) }
  const cell = (page, sheet, row, column) => page.evaluate(([name, r, c]) => {
    const on = globalThis.host.server().sheetNamed(name), found = on.cell(on.rows.keyAt(r), on.columns.keyAt(c))
    return found === undefined ? null : found.result === undefined ? found.typed : found.result.value ?? found.result.lastKnown ?? null
  }, [sheet, row, column])
  const isFormula = (page, row, column) => page.evaluate(([r, c]) => { const on = globalThis.host.server().sheetNamed('Sheet1'); return on.cell(on.rows.keyAt(r), on.columns.keyAt(c))?.formula !== undefined }, [row, column])
  const asked = async (page) => (await page.locator('dialog[open] h2').count()) === 0 ? '' : page.locator('dialog[open] h2').first().textContent()
  const press = async (page, name) => { await page.locator('dialog[open]').getByRole('button', { name, exact: true }).click(); await page.waitForTimeout(80) }
  const goTo = async (page, address) => { const box = page.getByLabel('Go to a cell or a name'); await box.fill(address); await box.press('Enter') }
  const bar = async (page) => (await page.locator('.ao-formula').textContent()).replace('\u200b', '')
  const row = (before, count = 1) => ({ edit: 'insertRows', before, count }), typed = (at, value) => ({ edit: 'setCells', at, values: [[value]] })
  const slow = (page, name) => page.evaluate((what) => { const real = navigator.clipboard[what].bind(navigator.clipboard); globalThis.allow = undefined; Object.defineProperty(navigator.clipboard, what, { configurable: true, value: (...all) => new Promise((go) => { globalThis.allow = () => { real(...all).then(go) } }) }) }, name)
  const allow = async (page) => { await page.waitForFunction(() => globalThis.allow !== undefined); await page.evaluate(() => { globalThis.allow() }); await page.waitForTimeout(200) }
  const command = async (page, name, item) => { await page.mouse.click(5, 5); await page.getByRole('button', { name, exact: true }).click(); await page.getByRole('menuitem', { name: item, exact: true }).click() }

  const cases = [
    ['S01 a cell that somebody changed while it was typed in', async (page) => {
      await seed(page, [['Sheet1!A1', 5]]); await goTo(page, 'A1'); await page.keyboard.type('7')
      await other(page, typed('Sheet1!A1', 9)); await page.keyboard.press('Enter'); await settled(page)
      test(await cell(page, 'Sheet1', 1, 1) === 9 && await asked(page) !== '', `The other number stays and the person is asked: ${await cell(page, 'Sheet1', 1, 1)}, "${await asked(page)}"`)
      await press(page, 'Type it again'); await page.keyboard.press('Enter'); await settled(page)
      test(await cell(page, 'Sheet1', 1, 1) === 7, `Typed again it goes in: ${await cell(page, 'Sheet1', 1, 1)}`)
    }],
    ['S01 a change beside the cell asks nothing', async (page) => {
      await seed(page, [['Sheet1!A1', 5]]); await goTo(page, 'A1'); await page.keyboard.type('7')
      await other(page, typed('Sheet1!A2', 9), row('Sheet1!1'), { edit: 'setStyle', range: 'Sheet1!A2', font: { bold: true } }); await page.keyboard.press('Enter'); await settled(page)
      test(await cell(page, 'Sheet1', 2, 1) === 7 && await asked(page) === '', `It goes to the cell that moved: ${await cell(page, 'Sheet1', 2, 1)}`)
    }],
    ['S01 the sheet is deleted while somebody types on it', async (page) => {
      await other(page, { edit: 'addSheet', name: 'Two', position: 2 }, typed('Sheet1!A1', 1)); await page.getByRole('tab', { name: 'Two' }).click(); await page.keyboard.type('77')
      await other(page, { edit: 'deleteSheet', sheet: 'Two' }); await page.waitForTimeout(150)
      const title = await asked(page), again = await page.locator('dialog[open]').getByRole('button', { name: 'Type it again', exact: true }).count()
      test(title !== '' && again === 0, `Nobody offers to type it into a cell that is gone: "${title}"`)
      if (again > 0) await press(page, 'Type it again'); else await press(page, 'Copy the text')
      await page.keyboard.press('Enter'); await settled(page)
      test(await cell(page, 'Sheet1', 1, 1) === 1, `The first cell of the other sheet stays: ${await cell(page, 'Sheet1', 1, 1)}`)
      if (again === 0) test(await page.evaluate(() => navigator.clipboard.readText()) === '77', 'The text is on the clipboard')
    }],
    ['S01 rows move while a question about a refused text is open', async (page) => {
      await seed(page, [['Sheet1!A2', 20], ['Sheet1!A3', 30]]); await goTo(page, 'A2'); await page.keyboard.type('=A3+SUM(1,,,)+)'); await page.keyboard.press('Enter'); await page.waitForTimeout(100)
      const title = await asked(page); await other(page, row('Sheet1!1')); await press(page, 'Type it again')
      test(title !== '' && await page.getByLabel('Go to a cell or a name').inputValue() === 'A3', `The text goes back to the cell it was typed in, which is now ${await page.getByLabel('Go to a cell or a name').inputValue()}`)
      test(await bar(page) === '=A4+SUM(1,,,)+)', `And it still means the same cell: ${await bar(page)}`)
    }],
    ['S11 rows move while a warning is open', async (page) => {
      await other(page, typed('Sheet1!A2', 20), typed('Sheet1!A1', 10), { edit: 'setInputRule', range: 'Sheet1!A2', rule: { allow: 'wholeNumber', is: 'between', value: 1, and: 50 }, whenWrong: { do: 'warn', title: 'High', text: 'High' } }); await goTo(page, 'A2'); await page.keyboard.type('99'); await page.keyboard.press('Enter'); await page.waitForTimeout(100)
      const title = await asked(page); await other(page, row('Sheet1!1')); await press(page, 'Keep it'); await page.waitForTimeout(100)
      for (let i = 0; i < 2 && await asked(page) !== ''; i++) { await press(page, 'Type it again'); await page.keyboard.press('Enter'); await page.waitForTimeout(100); if (await asked(page) !== '') await press(page, 'Keep it') }
      await settled(page); const now = [await cell(page, 'Sheet1', 2, 1), await cell(page, 'Sheet1', 3, 1)]
      test(title !== '' && now[0] === 10 && now[1] === 99, `The number lands on the cell that was meant, and its neighbour stays: ${now}`)
    }],
    ['S01 another tab while a number is half typed', async (page) => {
      await other(page, { edit: 'addSheet', name: 'Two', position: 2 }); await goTo(page, 'A1'); await page.keyboard.type('7'); await page.getByRole('tab', { name: 'Two' }).click(); await page.keyboard.type('8'); await page.keyboard.press('Enter'); await settled(page)
      const now = [await cell(page, 'Sheet1', 1, 1), await cell(page, 'Two', 1, 1), await page.getByRole('tab', { selected: true }).textContent()]
      test(now.join() === '7,8,Two', `Each number is on its own sheet, and the second one shows: ${now}`)
      await goTo(page, 'Sheet1!B1'); await page.keyboard.type('=A1+'); await page.getByRole('tab', { name: 'Two' }).click(); await page.mouse.click(60, 160); await page.keyboard.press('Enter'); await settled(page)
      test(await isFormula(page, 1, 2), 'A formula still takes a cell from another sheet')
    }],
    ['S02 rows move while a formula is typed', async (page) => {
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!A2', 20], ['Sheet1!A3', 30], ['Sheet1!A4', 40]]); await goTo(page, 'C1'); await page.keyboard.type('=A2+SUM($A$2:A4)'); await other(page, row('Sheet1!2'))
      await page.waitForTimeout(60); const says = await bar(page); await page.keyboard.type('+1'); await page.keyboard.press('Enter'); await settled(page)
      test(says === '=A3+SUM($A$3:A5)' && await cell(page, 'Sheet1', 1, 3) === 111, `The formula follows its cells: ${says}, ${await cell(page, 'Sheet1', 1, 3)}`)
      await goTo(page, 'D1'); await page.keyboard.type('=A3*2'); await other(page, { edit: 'deleteRows', rows: ['Sheet1!3'] }); await page.waitForTimeout(60)
      test(await bar(page) === '=#REF!*2', `A cell that goes leaves a mark in the formula: ${await bar(page)}`); await page.keyboard.press('Escape')
      await goTo(page, 'C1'); await page.keyboard.press('F2'); await other(page, row('Sheet1!2')); const sent = await page.evaluate(() => globalThis.host.received.length); await page.keyboard.press('Enter'); await page.waitForTimeout(80)
      test(await page.evaluate(() => globalThis.host.received.length) === sent, 'A formula that was only looked at is not sent')
      await goTo(page, 'E1'); await page.keyboard.type('='); await page.keyboard.press('ArrowDown'); await page.keyboard.press('ArrowDown'); await other(page, row('Sheet1!2')); await page.waitForTimeout(60); await page.keyboard.press('ArrowDown')
      test(await bar(page) === '=E5', `An arrow goes on from the cell that was pointed at: ${await bar(page)}`); await page.keyboard.press('Escape')
      await other(page, { edit: 'addSheet', name: 'Two', position: 2 }); await goTo(page, 'F1'); await page.keyboard.type('=Two!B1+A1'); await other(page, { edit: 'renameSheet', sheet: 'Two', name: 'Second half' }); await page.waitForTimeout(60)
      test(await bar(page) === "='Second half'!B1+A1", `A sheet that gets another name: ${await bar(page)}`); await page.keyboard.press('Escape')
    }],
    ['S07 cells that change after they were cut', async (page) => {
      await seed(page, [['Sheet1!A1', 100]]); await goTo(page, 'A1'); await page.keyboard.press(`${mod}+x`); await other(page, typed('Sheet1!A1', 900)); await goTo(page, 'B1'); await page.keyboard.press(`${mod}+v`); await settled(page); await page.waitForTimeout(100)
      const now = [await cell(page, 'Sheet1', 1, 1), await cell(page, 'Sheet1', 1, 2)]
      test(now[0] === 900 && now[1] !== 900, `The new number of the other person stays where it is: ${now}`)
      await page.keyboard.press(`${mod}+v`); await settled(page); await page.waitForTimeout(100)
      test(await cell(page, 'Sheet1', 1, 2) === 100 && await cell(page, 'Sheet1', 1, 1) === 900, `Pasted once more, what was cut goes in as a copy: ${await cell(page, 'Sheet1', 1, 2)}`)
      await goTo(page, 'B1'); await page.keyboard.press(`${mod}+x`); await other(page, row('Sheet1!1')); await goTo(page, 'D4'); await page.keyboard.press(`${mod}+v`); await settled(page); await page.waitForTimeout(100)
      test(await cell(page, 'Sheet1', 4, 4) === 100 && await cell(page, 'Sheet1', 2, 2) === null, 'A cut whose cells only moved is still a move')
    }],
    ['S07 another cell is chosen while the browser asks about the clipboard', async (page) => {
      await page.evaluate(() => navigator.clipboard.writeText('55')); await slow(page, 'read'); await goTo(page, 'B2'); await page.keyboard.press('Shift+F10'); await page.getByRole('menuitem', { name: 'Paste', exact: true }).click()
      await page.waitForFunction(() => globalThis.allow !== undefined); await goTo(page, 'D5'); await allow(page); await settled(page)
      const now = [await cell(page, 'Sheet1', 2, 2), await cell(page, 'Sheet1', 5, 4)]
      test(now[1] === null, `Nothing lands in the cell that was chosen later: ${now}`)
    }],
    ['S07 only values, from outside', async (page) => {
      await page.evaluate(() => navigator.clipboard.writeText('=1+3\t12%\t+A1')); await goTo(page, 'B2'); await page.keyboard.press(`${mod}+Shift+v`); await settled(page); await page.waitForTimeout(150)
      const now = [await cell(page, 'Sheet1', 2, 2), await cell(page, 'Sheet1', 2, 3), await cell(page, 'Sheet1', 2, 4)]
      test(now[0] === '=1+3' && now[1] === 0.12 && now[2] === '+A1' && !await isFormula(page, 2, 2), `A text that looks like a formula stays a text: ${now}`)
    }],
    ['U06 a second finger while the first one drags', async (page) => {
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!A2', 2]]); await goTo(page, 'A1:A2'); const box = await page.locator('.ao-grid').boundingBox(), from = { x: box.x + 34 + 64, y: box.y + 22 + 40 }
      const finger = (kind, id, x, y) => page.evaluate(([type, pointerId, clientX, clientY]) => { const { target } = globalThis.grip ??= { target: document.elementFromPoint(clientX, clientY) }; Element.prototype.setPointerCapture = () => undefined; Element.prototype.hasPointerCapture = () => false; target.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId, pointerType: 'touch', isPrimary: pointerId === 11, button: type === 'pointermove' ? -1 : 0, clientX, clientY })) }, [kind, id, x, y])
      await finger('pointerdown', 11, from.x, from.y); await finger('pointermove', 11, from.x, from.y + 40); await finger('pointerdown', 12, from.x + 200, from.y + 100); await finger('pointermove', 12, from.x + 200, from.y + 120); await finger('pointerup', 12, from.x + 200, from.y + 120); await page.waitForTimeout(80)
      const early = await page.evaluate(() => globalThis.host.received.length); await finger('pointermove', 11, from.x, from.y + 50); await finger('pointerup', 11, from.x, from.y + 50); await settled(page)
      const now = await Promise.all([3, 4, 5, 6].map((r) => cell(page, 'Sheet1', r, 1)))
      test(early === 0 && now.join() === '3,4,5,', `The second finger ends nothing, and the first one fills to where it stops: ${early} edits early, ${now}`)
    }],
    ['S05 a row is inserted while a row is made higher', async (page) => {
      await goTo(page, 'A1'); const box = await page.locator('.ao-grid').boundingBox(), x = box.x + 10, y = box.y + 22 + 100; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x, y + 30, { steps: 3 }); await other(page, row('Sheet1!3')); await page.waitForTimeout(60); await page.mouse.up(); await settled(page)
      const high = await page.evaluate(() => { const on = globalThis.host.server().sheetNamed('Sheet1'); return [...on.rowSizes].map(([key]) => on.rows.positionOf(key)) })
      test(high.join() === '' || high.join() === '6', `No other row gets the height: ${high.join() === '' ? 'none' : high}`)
    }],
    ['S06 rows move while a dialog holds their addresses', async (page) => {
      await seed(page, [['Sheet1!A1', 3], ['Sheet1!A2', 2], ['Sheet1!A3', 1], ['Sheet1!A4', 9]]); await goTo(page, 'A1:A3'); await command(page, 'Data', 'Sort by several columns'); await other(page, row('Sheet1!1')); await page.waitForTimeout(60)
      const sent = await page.evaluate(() => globalThis.host.received.length); await press(page, 'Sort'); await page.waitForTimeout(100)
      test(await page.evaluate(() => globalThis.host.received.length) === sent && await asked(page) !== '', `The old addresses are not used: "${await asked(page)}"`)
    }],
    ['S01 the file closes while somebody types', async (page) => {
      await goTo(page, 'A1'); await page.keyboard.type('7'); await page.waitForTimeout(60)
      const before = await page.evaluate(() => globalThis.host.view().unfinished), after = await page.evaluate(() => { globalThis.host.finish(); return [globalThis.host.view().unfinished, globalThis.host.view().waiting] }); await settled(page)
      test(before === 1 && after.join() === '0,1' && await cell(page, 'Sheet1', 1, 1) === 7, `The number is on its way before the page goes: ${before} unfinished, then ${after}`)
      await goTo(page, 'A1'); await page.keyboard.press('F2'); test(await page.evaluate(() => globalThis.host.view().unfinished) === 0, 'A cell that is only looked at holds nothing up'); await page.keyboard.press('Escape')
      await page.keyboard.type('=A3+SUM(1,,,)+)'); await page.keyboard.press('Enter'); await page.waitForTimeout(80)
      test(await page.evaluate(() => globalThis.host.view().unfinished) === 1 && await asked(page) !== '', 'A text that was not taken counts until the person answers')
      await press(page, 'Leave it out'); test(await page.evaluate(() => globalThis.host.view().unfinished) === 0, 'And not after that')
    }],
    ['U05 a way round the editor with the keyboard', async (page) => {
      const where = () => page.evaluate(() => { const at = document.activeElement; return at.closest('.ao-bar, .ao-formula-bar, .ao-tabs, .ao-status, .ao-panel-room')?.classList.item(0) ?? (at.matches('.ao-sheet-field') ? 'cells' : at.tagName) })
      await goTo(page, 'A1'); await page.keyboard.type('12'); const seen = []
      for (let i = 0; i < 6; i++) { await page.keyboard.press('F6'); seen.push(await where()) }
      await settled(page); test(await cell(page, 'Sheet1', 1, 1) === 12, 'A number that is half typed goes in first')
      test(new Set(seen).size === 5 && seen.includes('cells') && seen[0] === seen[5], `F6 goes round: ${seen.join(', ')}`)
      for (let i = 0; i < 6; i++) { await page.keyboard.press('F6'); if (await where() === 'cells') break }
      await page.keyboard.press('Shift+F6'); const back = await where(); await page.keyboard.press('F6'); test(back !== 'cells' && await where() === 'cells', `Shift and F6 go back: ${back}`)
      test((await page.locator('.ao-sheet-field').getAttribute('aria-description')).includes('F6'), 'A screen reader says so')
    }],
  ]
  return async (only) => { for (const [name, go] of cases) { if (only !== undefined && !name.includes(only)) continue; console.log(name); try { await open('empty', go) } catch (error) { test(false, error.message.split('\n')[0]) } } }
}
