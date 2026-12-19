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
    ['S01 one text into many cells, and one of them changes meanwhile', async (page) => {
      const four = (from) => Promise.all([0, 1, 2, 3].map((i) => cell(page, 'Sheet1', from + i, 1)))
      const typeInAll = async (address, text, meanwhile) => { await goTo(page, address); await page.keyboard.type(text); await meanwhile(); await page.waitForTimeout(60); await page.keyboard.press('Control+Enter'); await settled(page) }
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!A2', 2], ['Sheet1!A3', 3], ['Sheet1!A4', 4]])
      await typeInAll('A1:A4', '7', () => other(page, typed('Sheet1!A3', 900))); let now = await four(1)
      test(now.join() === '1,2,900,4' && await asked(page) !== '', `The number of the other person stays, and the person is asked: ${now}, "${await asked(page)}"`); if (await asked(page) !== '') await press(page, 'Leave it out')
      await typeInAll('A1:A4', '7', () => other(page, typed('Sheet1!A3', 901), row('Sheet1!1'))); now = await four(2)
      test(now.join() === '1,2,901,4' && await asked(page) !== '', `Also when a row comes in above them after that: ${now}, "${await asked(page)}"`); if (await asked(page) !== '') await press(page, 'Leave it out')
      await typeInAll('A2:A5', '7', () => other(page, row('Sheet1!1'), typed('Sheet1!B4', 5))); now = await four(3)
      test(now.join() === '7,7,7,7' && await asked(page) === '', `A row above them and a number beside them ask nothing: ${now}, "${await asked(page)}"`); if (await asked(page) !== '') await press(page, 'Leave it out')
      await typeInAll('A3:A6', '8', () => other(page, row('Sheet1!5'))); const inside = await asked(page)
      now = await Promise.all([3, 4, 5, 6, 7].map((r) => cell(page, 'Sheet1', r, 1)))
      test(inside === '' ? now.join() === '8,8,8,8,8' || now.join() === '8,8,,8,8' : now.join() === '7,7,,7,7', `A row that comes in between them: all of it or a question, ${now}, "${inside}"`)
    }],
    ['S04 a cell changes while it is filled over', async (page) => {
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!A2', 2]]); await goTo(page, 'A1:A2'); const box = await page.locator('.ao-grid').boundingBox(), x = box.x + 34 + 64, y = box.y + 22 + 40
      await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x, y + 50, { steps: 3 }); await other(page, typed('Sheet1!A4', 900)); await page.waitForTimeout(60); await page.mouse.up(); await settled(page)
      const now = await Promise.all([3, 4, 5].map((r) => cell(page, 'Sheet1', r, 1)))
      test(now.join() === ',900,' && await asked(page) !== '', `The number of the other person stays: ${now}, "${await asked(page)}"`); if (await asked(page) !== '') await press(page, 'Close')
      await goTo(page, 'A1:A2'); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x, y + 50, { steps: 3 }); await other(page, typed('Sheet1!B4', 5)); await page.mouse.up(); await settled(page)
      const again = await Promise.all([3, 4, 5].map((r) => cell(page, 'Sheet1', r, 1))); test(again.join() === '3,4,5' && await asked(page) === '', `Done again, it fills, and a change beside it asks nothing: ${again}, "${await asked(page)}"`)
    }],
    ['S07 a cell changes while others are dragged onto it', async (page) => {
      const drag = async (copy) => {
        await goTo(page, 'A1:A2'); const box = await page.locator('.ao-grid').boundingBox(), x = box.x + 34 + 64, y = box.y + 22 + 12
        if (copy) await page.keyboard.down('Alt'); await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + 128, y, { steps: 4 }); await other(page, typed('Sheet1!C2', copy ? 900 : 901)); await page.waitForTimeout(60); await page.mouse.up(); if (copy) await page.keyboard.up('Alt'); await settled(page)
        return [await cell(page, 'Sheet1', 1, 1), await cell(page, 'Sheet1', 1, 3), await cell(page, 'Sheet1', 2, 3)]
      }
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!A2', 2], ['Sheet1!C2', 3]]); let now = await drag(true)
      test(now.join() === '1,,900' && await asked(page) !== '', `A copy does not cover it: ${now}, "${await asked(page)}"`); if (await asked(page) !== '') await press(page, 'Close')
      now = await drag(false); const title = await asked(page); test(now.join() === '1,,901' && title !== '', `A move does not either: ${now}, "${title}"`)
    }],
    ['S07 a cell changes while the browser asks about the clipboard', async (page) => {
      await seed(page, [['Sheet1!B2', 1], ['Sheet1!B3', 2]]); await page.evaluate(() => navigator.clipboard.writeText('55\n56')); await slow(page, 'read'); await goTo(page, 'B2'); await page.keyboard.press('Shift+F10'); await page.getByRole('menuitem', { name: 'Paste', exact: true }).click()
      await other(page, typed('Sheet1!B3', 900)); await allow(page); await settled(page)
      const now = [await cell(page, 'Sheet1', 2, 2), await cell(page, 'Sheet1', 3, 2)]; test(now.join() === '1,900' && await asked(page) !== '', `The number of the other person stays: ${now}, "${await asked(page)}"`)
    }],
    ['S05 a cell changes while the question about it is open', async (page) => {
      await seed(page, [['Sheet1!A1', 1], ['Sheet1!B1', 2]]); await goTo(page, 'A1:B1'); const merge = page.getByRole('button', { name: 'Merge cells', exact: true }); if (await merge.count() > 0) await merge.click(); else await command(page, 'More', 'Merge cells'); await page.waitForTimeout(80)
      const title = await asked(page); await other(page, typed('Sheet1!B1', 900)); await page.waitForTimeout(60); await press(page, 'Do it anyway'); await settled(page)
      test(title !== '' && await cell(page, 'Sheet1', 1, 2) === 900 && await asked(page) !== '', `"Do it anyway" holds for what stood there when it was asked: "${title}", ${await cell(page, 'Sheet1', 1, 2)}, "${await asked(page)}"`)
    }],
    ['S17 a cell changes while a dialog that writes it is open', async (page) => {
      await seed(page, [['Sheet1!A1', 3], ['Sheet1!B1', '=A1*2']]); await goTo(page, 'B1'); await command(page, 'Formulas', 'Find an input for a result'); const field = (name) => page.locator('dialog[open]').getByLabel(name)
      await field('Make the result in').fill('B1'); await field('Equal to').fill('100'); await field('By changing the number in').fill('A1'); await other(page, typed('Sheet1!A1', 900)); await page.waitForTimeout(60); await press(page, 'Find it'); await settled(page)
      test(await cell(page, 'Sheet1', 1, 1) === 900 && await asked(page) !== '', `The number of the other person stays: ${await cell(page, 'Sheet1', 1, 1)}, "${await asked(page)}"`)
    }],
    ['S11 a cell changes while its list of choices is open', async (page) => {
      await other(page, typed('Sheet1!A1', 'Low'), { edit: 'setInputRule', range: 'Sheet1!A1', rule: { allow: 'list', from: ['Low', 'Base', 'High'] } }); await goTo(page, 'A1'); await page.keyboard.press('Alt+ArrowDown'); await page.getByRole('menuitem', { name: 'Base' }).waitFor()
      await other(page, typed('Sheet1!A1', 'High')); await page.waitForTimeout(60); await page.getByRole('menuitem', { name: 'Base' }).click(); await settled(page)
      test(await cell(page, 'Sheet1', 1, 1) === 'High' && await asked(page) !== '', `The choice of the other person stays: ${await cell(page, 'Sheet1', 1, 1)}, "${await asked(page)}"`)
    }],
    ['S09 the file changes while all is replaced', async (page) => {
      const among = (...edits) => page.evaluate((all) => { [...document.querySelectorAll('button')].find((b) => b.textContent === 'Replace all').click(); globalThis.host.other(all) }, edits)
      await seed(page, [['Sheet1!A1', 'cat 1'], ['Sheet1!A2', 'cat 2'], ['Sheet1!A3', 'cat 3']]); await page.keyboard.press(`${mod}+f`); await page.getByLabel('Find', { exact: true }).fill('cat'); await page.getByLabel('Replace with').fill('dog')
      await among(typed('Sheet1!A2', 'cat 900'), typed('Sheet1!A3', 'owl')); await settled(page); await page.waitForTimeout(150)
      const now = [await cell(page, 'Sheet1', 1, 1), await cell(page, 'Sheet1', 2, 1), await cell(page, 'Sheet1', 3, 1)]
      test((now.join() === 'dog 1,dog 900,owl' && await asked(page) === '') || (now.join() === 'cat 1,cat 900,owl' && await asked(page) !== ''), `Nothing of the other person is lost: ${now}, "${await asked(page)}"`)
      await seed(page, [['Sheet1!A1', 'cat 1'], ['Sheet1!A2', 'cat 2'], ['Sheet1!A3', 'cat 3']]); await page.getByLabel('Find', { exact: true }).press('Enter'); await page.waitForTimeout(150)
      const shown = await page.getByLabel('Go to a cell or a name').inputValue(), line = Number(shown.slice(1)); await other(page, typed(`Sheet1!${shown}`, 'owl')); await page.waitForTimeout(60); await page.getByRole('button', { name: 'Replace', exact: true }).click(); await page.waitForTimeout(200); await settled(page)
      const all = [await cell(page, 'Sheet1', 1, 1), await cell(page, 'Sheet1', 2, 1), await cell(page, 'Sheet1', 3, 1)]
      test(all[line - 1] === 'owl' && all.filter((t) => t.startsWith('cat')).length === 2, `"Replace" changes no cell that was not shown: ${shown}, ${all}`)
    }],
    ['S15 a note is written while somebody else changes it', async (page) => {
      await other(page, { edit: 'setNote', cell: 'Sheet1!A1', text: 'First' }); await goTo(page, 'A1'); await page.keyboard.press('Shift+F2'); const box = page.getByLabel('Write a note'); await box.fill('Mine'); await other(page, { edit: 'setNote', cell: 'Sheet1!A1', text: 'Theirs' }); await page.waitForTimeout(80)
      const stays = await box.inputValue(); test(stays === 'Mine', `What is half written stays: ${stays}`); if (stays !== 'Mine') await box.fill('Mine'); await page.getByRole('button', { name: 'Save the note' }).click(); await settled(page)
      const note = await page.evaluate(() => JSON.stringify(globalThis.host.server().sheetNamed('Sheet1').parts.notes ?? null)); test(note.includes('Theirs') && await asked(page) !== '', `The other note stays until the person knows: "${await asked(page)}"`)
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
