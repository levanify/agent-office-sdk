import { nameGoes } from './name-tags.mjs'
import { readdir } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { at, letter, Ledger, random } from './sheet-editor-ledger.mjs'
import { servePage } from './sheet-editor-page.mjs'
import { cellReader, cellsOf } from './sheet-editor-picture.mjs'
import { panelChecks } from './sheet-editor-panels.mjs'
import { meanwhileChecks } from './sheet-editor-meanwhile.mjs'
import { oldNumbers, withAddIn } from './sheet-editor-old.mjs'

const only = process.argv[2], apple = process.platform === 'darwin', mod = apple ? 'Meta' : 'Control'
let problems = 0, planted
const test = (ok, text) => { if (planted !== undefined) { if (!ok) planted = [...planted, text]; return } if (!ok) problems++; console.log(`  ${ok ? 'passes ' : 'PROBLEM'}  ${text}`) }
const same = (is, must) => JSON.stringify(is) === JSON.stringify(must)
const quiet = (page) => page.evaluate(async () => { const frame = () => new Promise((go) => requestAnimationFrame(go)); for (let i = 0; i < 200 && globalThis.host.view().waiting > 0; i++) await new Promise((go) => setTimeout(go, 5)); await frame(); await new Promise((go) => setTimeout(go, 130)); await frame(); await frame() })
const nameBox = (page) => page.getByLabel('Go to a cell or a name').inputValue()
const seenCells = (page) => page.evaluate(() => Object.fromEntries([...document.querySelectorAll('[role=gridcell]')].filter((c) => c.textContent !== '').map((c) => { const [, r, n] = /-r(\d+)c(\d+)$/.exec(c.id); return [`${String.fromCharCode(64 + Number(n))}${r}`, c.textContent] })))
const keptCells = (page, sheet) => page.evaluate((name) => { const on = globalThis.host.server().sheetNamed(name), found = []; for (const [row, cells] of on.filledRows) for (const [column, cell] of cells) if (cell.formula !== undefined || cell.typed !== null) found.push([`${String.fromCharCode(64 + on.columns.positionOf(column))}${on.rows.positionOf(row)}`, cell.typed, cell.formula !== undefined]); return found }, sheet)
const placeOf = async (page, column, row) => { const { x, y } = await page.locator('.ao-grid').boundingBox(); return [x + 34 + (column - 0.5) * 64, y + 22 + (row - 0.5) * 20] }
const picture = async (page) => { const { x, y, width, height } = await page.locator('.ao-grid').boundingBox(); return page.screenshot({ clip: { x, y, width, height: Math.floor(height) } }) }

async function walk(served, steps, seed) {
  const { page, errors, close } = await served.open('empty'), l = new Ledger(), { below, pick } = random(seed), did = [], reads = await cellReader(page.context()), widthOfGrid = async () => (await page.locator('.ao-grid').boundingBox()).width
  let copied, pictures = 0, texts = 0
  await page.evaluate(() => { globalThis.host.answerAfter(5) })
  const press = (key) => page.keyboard.press(key), fail = (what) => ({ what, did: did.slice(-3).join(', then ') })
  const formula = () => { if (l.row < 3) return String(below(99)); return `=${at(1 + below(8), 1 + below(l.row - 1))}+${at(1 + below(8), 1 + below(l.row - 1))}` }
  const typedText = () => pick([() => String(below(900) - 200), () => `${pick(['Plum', 'Pear', 'Fig'])} ${below(50)}`, formula, formula])()
  try {
    for (let i = 0; i < steps; i++) {
      if (l.column > 7 || l.row > 22) { await page.mouse.click(...await placeOf(page, 2, 3)); l.pick(2, 3); did.push('click B3') }
      const kind = below(14)
      if ((kind === 9 || kind === 12) && l.inBox().length > 1) { const c = 1 + below(5), r = 1 + below(20); did.push(`click ${at(c, r)}`); await page.mouse.click(...await placeOf(page, c, r)); l.pick(c, r) }
      if (kind < 5) { const text = typedText(), key = pick(['Enter', 'Enter', 'Tab', 'Shift+Enter', 'ArrowRight', 'ArrowDown']), points = text.startsWith('=') && key.startsWith('Arrow'); did.push(`type ${text} in ${at(l.column, l.row)} and ${points ? 'Enter' : key}`); await page.keyboard.type(text); await press(points ? 'Enter' : key); l.type(text, points ? 'Enter' : key) }
      else if (kind === 5) { did.push('type and Escape'); await page.keyboard.type('12'); await press('Escape') }
      else if (kind < 8) { const c = 1 + below(7), r = 1 + below(22); did.push(`click ${at(c, r)}`); await page.mouse.click(...await placeOf(page, c, r)); l.pick(c, r) }
      else if (kind === 8) { const key = pick(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight']); did.push(key); await press(key); l.arrow(key) }
      else if (kind === 9) { const right = below(3), down = below(3); did.push(`reach ${right} right and ${down} down, and Delete`); for (let k = 0; k < right; k++) await press('Shift+ArrowRight'); for (let k = 0; k < down; k++) await press('Shift+ArrowDown'); l.reach = { column: l.column + right, row: l.row + down }; const some = l.inBox().some(([c, r]) => l.cells.has(at(c, r))); if (some) { await press('Delete'); l.delete() } }
      else if (kind === 10) { const now = l.cells.get(at(l.column, l.row)); if (now === undefined || now.formula !== undefined) continue; did.push(`F2 in ${at(l.column, l.row)}, 7 and Enter`); await press('F2'); await page.keyboard.type('7'); await press('Enter'); l.type(`${l.typed(at(l.column, l.row))}7`, 'Enter') }
      else if (kind === 11) { const back = below(3) > 0; if ((back ? l.back : l.forth).length === 0) continue; did.push(back ? 'undo' : 'redo'); await press(`${mod}+${back ? 'z' : 'Shift+z'}`); if (back) l.undo(); else l.redo() }
      else if (kind === 12) { const right = below(2), down = below(3); did.push(`copy ${right + 1} by ${down + 1} cells at ${at(l.column, l.row)}`); for (let k = 0; k < right; k++) await press('Shift+ArrowRight'); for (let k = 0; k < down; k++) await press('Shift+ArrowDown'); l.reach = { column: l.column + right, row: l.row + down }; await press(`${mod}+c`); copied = { cells: l.copy(), column: l.column, row: l.row, right, down } }
      else { if (copied === undefined) continue; const c = copied.column + below(2), r = copied.row + below(4); if (c > 7 || r > 22) continue; did.push(`paste in ${at(c, r)}`); await page.mouse.click(...await placeOf(page, c, r)); l.pick(c, r); 
        const same = JSON.stringify(l.around(copied).map(([, , value]) => value?.formula ?? value?.number ?? value?.text ?? null)) === JSON.stringify(copied.cells.map(([, , value]) => value?.formula ?? value?.number ?? value?.text ?? null)), refused = !same && copied.cells.some(([, , value]) => value?.formula !== undefined)
        await press(`${mod}+v`); if (!refused) l.paste(copied.cells); copied = undefined }
      await quiet(page)
      const look = async () => {
        const is = await nameBox(page), must = at(l.column, l.row), seen = await seenCells(page), should = Object.fromEntries([...l.cells.keys()].map((where) => [where, l.shown(where)])), wrong = [...new Set([...Object.keys(seen), ...Object.keys(should)])].find((where) => (seen[where] ?? '') !== (should[where] ?? ''))
        if (is !== must) return `the chosen cell is ${is} and should be ${must}`
        if (wrong !== undefined) return `${wrong} shows "${seen[wrong] ?? ''}" and should show "${should[wrong] ?? ''}"`
        const bar = (await page.locator('.ao-formula').textContent()).replace('\u200b', ''), words = l.typed(must)
        return bar === words ? undefined : `the formula bar says "${bar}" and should say "${words}"`
      }
      let not = await look()
      for (let tries = 0; not !== undefined && tries < 20; tries++) { await page.waitForTimeout(50); not = await look() }
      if (not !== undefined) return fail(not)
      const kept = await keptCells(page, 'Sheet1'), missing = kept.filter(([where]) => !l.cells.has(where)).length
      if (missing > 0 || kept.length !== l.cells.size || kept.some(([where, typed, isFormula]) => isFormula !== (l.cells.get(where).formula !== undefined) || !isFormula && typed !== (l.cells.get(where).number ?? l.cells.get(where).text))) return fail('the server holds other cells than were typed')
      if (i % 30 === 29 || i === steps - 1) {
        await press('Escape'); await page.mouse.click(...await placeOf(page, 1, 24)); await page.mouse.move(5, 5); await quiet(page); await page.waitForTimeout(120)
        const now = await picture(page), all = cellsOf(l, at, await widthOfGrid()), { wrong, read } = await reads(now, all), [one] = all.filter(({ text }) => /\d/.test(text) && text.length < 7)
        texts += read
        if (wrong.length > 0) return fail(`the picture does not show the ledger: ${wrong.slice(0, 3).join('. ')}`)
        if (pictures === 0 && one !== undefined) { const other = all.map((cell) => cell === one ? { ...cell, text: cell.text.replace(/\d/, (d) => String((Number(d) + 1) % 10)) } : cell), found = await reads(now, Object.assign(other, { width: all.width })); if (found.wrong.length !== 1) return fail(`a number that differs by one digit is not noticed in ${one.where}`) }
        await page.evaluate(() => { globalThis.openAgain(); globalThis.host.answerAfter(5) }); await page.waitForTimeout(250); await page.mouse.click(...await placeOf(page, 1, 24)); await page.mouse.move(5, 5); await quiet(page); await page.waitForTimeout(120)
        pictures++
        const anew = await picture(page)
        if (!now.equals(anew)) return fail('the picture is not the one of the same file opened anew')
        l.pick(1, 24); l.back = []; l.forth = []; copied = undefined
      }
    }
    return errors.length > 0 ? fail(`the page reported ${errors[0]}`) : { steps, pictures, texts, cells: l.cells.size }
  } finally { await close() }
}

const open = async (what, go, how) => { const { page, errors, close } = await served.open(what, how); try { page.setDefaultTimeout(6_000); await page.evaluate(() => { globalThis.host.answerAfter(5) }); await go(page); if (errors.length > 0) test(false, `the page reported ${errors[0]}`) } finally { await close() } }
const goTo = async (page, address) => { const box = page.getByLabel('Go to a cell or a name'); await box.fill(address); await box.press('Enter') }
const keys = async (page, list) => { for (const key of list.split(' ')) await page.keyboard.press(key.replace('Mod', mod)) }
const received = (page, from = 0) => page.evaluate((n) => globalThis.host.received.slice(n).flatMap((r) => r.edits), from)
const chosen = (page) => page.evaluate(() => { const all = [...document.querySelectorAll('[role=gridcell][aria-selected=true]')].map((c) => /-r(\d+)c(\d+)$/.exec(c.id).slice(1).map(Number)), name = ([r, c]) => `${String.fromCharCode(64 + c)}${r}`; return all.length === 0 ? '' : all.length === 1 ? name(all[0]) : `${name(all[0])}:${name(all.at(-1))}` })

async function moving(page) {
  const table = [
    ['A5', 'Mod+ArrowRight', 'C5'], ['C5', 'Mod+ArrowRight', 'H5'], ['H5', 'Mod+ArrowRight', 'XFD5'], ['C7', 'Mod+ArrowDown', 'C10'], ['C10', 'Mod+ArrowDown', 'C14'], ['C14', 'Mod+ArrowDown', 'C20'], ['C20', 'Mod+ArrowDown', 'C1048576'], ['C20', 'Mod+ArrowUp', 'C14'], ['H5', 'Mod+ArrowLeft', 'C5'], ['H9', 'Home', 'C9'], ['H9', 'Mod+Home', 'C5'], ['A1', 'Mod+End', 'H20'],
    ['D6', 'ArrowLeft ArrowUp', 'C5'], ['A1', 'ArrowUp ArrowLeft', 'A1'], ['D6', 'Tab Tab Enter', 'D7'], ['D6', 'Tab Tab Shift+Enter', 'F5'], ['D6', 'Shift+Tab', 'C6'], ['D6', 'Shift+Enter', 'D5'],
  ]
  const wrong = []
  for (const [from, press, must] of table) { await goTo(page, from); await keys(page, press); const is = await nameBox(page); if (is !== must) wrong.push(`${from} ${press} goes to ${is}, not ${must}`) }
  test(wrong.length === 0, wrong.length === 0 ? `${table.length} ways to move land where Excel lands` : wrong.join('; '))
  const areas = [['D6', 'Shift+ArrowRight Shift+ArrowDown', 'D6:E7'], ['C5', 'Mod+Shift+ArrowRight', 'C5:H5'], ['C5', 'Mod+Shift+ArrowRight Mod+Shift+ArrowDown', 'C5:H7'], ['D6', 'Shift+ArrowUp Shift+ArrowLeft', 'C5:D6'], ['D12', 'Shift+Home', 'C12:D12']], off = []
  for (const [from, press, must] of areas) { await goTo(page, from); await keys(page, press); await quiet(page); const is = await chosen(page); if (is !== must) off.push(`${from} ${press} chooses ${is}, not ${must}`) }
  for (const [press, must] of [['Control+Space', 'D:D'], ['Shift+Space', '6:6']]) { await goTo(page, 'D6'); await keys(page, press); const is = await nameBox(page); if (is !== must) off.push(`${press} chooses ${is}, not ${must}`) }
  test(off.length === 0, off.length === 0 ? `${areas.length + 2} ways to choose an area choose what Excel chooses` : off.join('; '))
}
async function shortcuts(page) {
  const wrong = [], at = async (cell, press, must) => { await goTo(page, cell); const { length } = await page.evaluate(() => globalThis.host.received); await keys(page, press); await quiet(page); const is = await received(page, length); if (!same(is, must)) wrong.push(`${press} on ${cell} sent ${JSON.stringify(is).slice(0, 200)}`) }
  await at('D6', 'Mod+b', [{ edit: 'setStyle', range: 'Model!D6', font: { bold: true } }])
  await at('D6', 'Mod+i', [{ edit: 'setStyle', range: 'Model!D6', font: { italic: true } }])
  await at('D6', 'Mod+u', [{ edit: 'setStyle', range: 'Model!D6', font: { underline: 'single' } }])
  await at('D6', 'Control+Shift+Digit5', [{ edit: 'setStyle', range: 'Model!D6', numberFormat: '0%' }])
  await at('E6', 'Mod+d', [{ edit: 'fillCells', range: 'Model!E5:E6', direction: 'down', mode: 'copy', from: 1 }])
  await at('E7', 'Mod+r', [{ edit: 'fillCells', range: 'Model!D7:E7', direction: 'right', mode: 'copy', from: 1 }])
  await at('D6', 'Delete', [{ edit: 'clearCells', range: 'Model!D6', what: 'content' }])
  await at('D21', 'Alt+Equal Enter', [{ edit: 'setCells', at: 'Model!D21', values: [['=SUM(D20)']] }])
  test(wrong.length === 0, wrong.length === 0 ? 'Bold, italic, underline, percent, fill down, fill right, delete and sum send the right change' : wrong.join('; '))
}
async function typing(page) {
  const cell = async (address) => (await keptCells(page, 'Model')).find(([where]) => where === address), text = () => page.locator('textarea.ao-sheet-field').inputValue(), words = async (address) => { await goTo(page, address); await quiet(page); return (await page.locator('.ao-formula').textContent()).replace('\u200b', '') }
  await goTo(page, 'J5'); await page.keyboard.type("=SU"); await page.waitForTimeout(200)
  test(await page.locator('.ao-suggestion').first().getAttribute('aria-selected') === 'true' && (await page.locator('.ao-suggestion').first().textContent()).startsWith('SUM'), 'Typing =SU offers SUM first')
  await keys(page, 'Tab'); test(await text() === '=SUM(', 'Tab takes the function')
  await page.keyboard.type('C5:D5'); await keys(page, 'F4'); test(await text() === '=SUM($C$5:$D$5' || await text() === '=SUM(C5:$D$5', `F4 fixes the reference: ${await text()}`)
  await keys(page, 'Enter'); test((await words('J5')).endsWith(')'), 'Enter closes the bracket')
  await goTo(page, 'J6'); await page.keyboard.type('='); await page.mouse.click(...await onSheet(page, 'E', 6)); await page.keyboard.type('*2'); await keys(page, 'Enter'); test(await words('J6') === '=E6*2', `A click while typing puts the cell in the formula: ${await words('J6')}`)
  await goTo(page, 'J7'); await page.keyboard.type('='); await keys(page, 'ArrowLeft ArrowLeft Shift+ArrowUp'); test(await text() === '=H6:H7', `Arrows while typing point at cells: ${await text()}`); await keys(page, 'Escape')
  await goTo(page, 'J8'); await page.keyboard.type('one'); await keys(page, 'Alt+Enter'); await page.keyboard.type('two'); await keys(page, 'Enter'); await quiet(page); test((await cell('J8'))?.[1] === 'one\ntwo', 'Alt and Enter begin a new line in the cell')
  await goTo(page, 'J10:K11'); await page.keyboard.type('5'); await keys(page, `${mod}+Enter`); await quiet(page); test((await Promise.all(['J10', 'K10', 'J11', 'K11'].map(cell))).every((c) => c?.[1] === 5), `${apple ? 'Command' : 'Control'} and Enter fill the whole selection`)
  for (const [typed, value, shown] of [['12%', 0.12, '12%'], ['1,234.5', 1234.5, '1,234.50'], ['007', 7, '7'], ["'007", '007', '007'], ['TRUE', true, 'TRUE'], ['(45)', -45, undefined]]) {
    await goTo(page, 'L5'); await keys(page, 'Delete'); await page.keyboard.type(typed); await keys(page, 'Enter'); await quiet(page); await page.waitForTimeout(140); const is = (await cell('L5'))?.[1], seen = (await seenCells(page))['L5']
    test(is === value && (shown === undefined || seen?.trim() === shown), `Typing ${typed} keeps ${JSON.stringify(is)} and shows ${seen}`)
    await goTo(page, 'L5'); await page.evaluate(() => globalThis.host.edit([{ edit: 'clearCells', range: 'Model!L5', what: 'everything' }], 'Clear')); await quiet(page)
  }
}
async function onSheet(page, column, row) { const [x, y] = await page.evaluate(([c, r]) => { const wide = { A: 237.33, B: 18.67 }, rows = [25, 20, 16], box = document.querySelector('.ao-grid').getBoundingClientRect(), index = c.charCodeAt(0) - 65; return [box.x + 56 + 237.33 + 18.67 + Math.max(0, index - 2) * 82.67 + (wide[c] === undefined ? 40 : -100), box.y + 22 + 64 + (r - 4) * 20 + 10] }, [column, row]); return [x, y] }
async function clipboard(page) {
  const typed = async (address) => (await keptCells(page, 'Model')).find(([where]) => where === address)?.[1], words = async (address) => { await goTo(page, address); await quiet(page); return (await page.locator('.ao-formula').textContent()).replace('\u200b', '') }
  const copy = async (address) => { await goTo(page, address); await keys(page, 'Mod+c') }, paste = async (address, how = 'Mod+v') => { await goTo(page, address); await keys(page, how); await quiet(page) }
  const clip = () => page.evaluate(async () => { const [item] = await navigator.clipboard.read(); return { text: await navigator.clipboard.readText(), html: await (await item.getType('text/html')).text() } })
  const put = (text, html) => page.evaluate(async ([plain, rich]) => { await navigator.clipboard.write([new ClipboardItem({ 'text/plain': new Blob([plain], { type: 'text/plain' }), ...(rich === undefined ? {} : { 'text/html': new Blob([rich], { type: 'text/html' }) }) })]) }, [text, html])
  await copy('E7'); await paste('E25'); test(await words('E25') === '=E23*E24', `A formula moves with the paste: ${await words('E25')}`)
  await copy('E7'); await paste('E26', 'Mod+Shift+v'); test(Math.abs(await typed('E26') - 1265.355) < 0.01, 'Values only keeps the number and not the formula')
  await copy('C6:E7'); const out = await clip(); test(out.text === '2.40\t2.50\t2.58\r\n984.0 \t1,137.5 \t1,265.4 ' && /<table[^>]*>/.test(out.html) && /font-weight:700/.test(out.html) && /color:#1F5EFF/i.test(out.html), `Excel gets tabs and a table with formats: ${JSON.stringify(out.text)}`)
  await put('', '<html><body><table><tr><td style="font-weight:700;color:#C00000;background-color:#FFFF00">North</td><td style="mso-number-format:\'#,##0.00\'">1,250.50</td></tr><tr><td>South</td><td style="mso-number-format:\'0%\'">12%</td></tr></table></body></html>'); await paste('J12')
  const styled = await page.evaluate(() => { const book = globalThis.host.server(), on = book.sheets[0], at = (r, c) => book.style(on.cell(on.rows.keyAt(r), on.columns.keyAt(c)).style); return [at(12, 10).font.bold, at(12, 10).fill.pattern, at(12, 11).numberFormat, at(13, 11).numberFormat] })
  test(same([await typed('J12'), await typed('K12'), await typed('K13')], ['North', 1250.5, 0.12]) && same(styled, [true, 'solid', '#,##0.00', '0%']), `A table from Excel keeps numbers and formats: ${styled.join(', ')}, ${JSON.stringify([await typed('J12'), await typed('K12'), await typed('K13')])}`)
  await put('a\tb\n"two\nlines"\t3'); await paste('J16'); test(same([await typed('J16'), await typed('K16'), await typed('J17'), await typed('K17')], ['a', 'b', 'two\nlines', 3]), 'Text with tabs and quoted lines lands in its cells')
  await goTo(page, 'J12:K13'); await keys(page, 'Mod+x'); await paste('M12'); test(await typed('M12') === 'North' && await typed('J12') === undefined, 'Cut and paste moves the cells')
  await put('=HYPERLINK("http://x")\t+1'); await paste('J20'); test(await page.locator('dialog').count() === 0, `A pasted formula is ${JSON.stringify(await words('J20'))}`)
  const inAnotherWay = async (address, how) => { await goTo(page, address); await keys(page, 'Mod+Alt+v'); const box = page.getByRole('dialog', { name: 'Paste' }); if (how.sum !== undefined) await box.getByLabel('With the numbers already there').selectOption({ label: how.sum }); for (const tick of how.ticks ?? []) await box.getByLabel(tick).check(); await box.getByRole('button', { name: 'Paste', exact: true }).click(); await quiet(page); await page.waitForTimeout(80) }
  const seed = (edits) => page.evaluate((all) => { globalThis.host.edit(all, 'Seed') }, edits), question = () => page.locator('dialog').textContent()
  await seed([{ edit: 'setCells', at: 'Model!P20', values: [[5, 6], ['=P20*2', 8]] }]); await put('', '<table><tr><td>1000</td><td></td></tr><tr><td>1000</td><td>1000</td></tr></table>'); await inAnotherWay('P20', { sum: 'Multiply', ticks: ['Skip empty cells'] })
  test(same([await typed('P20'), await typed('Q20'), await words('P21'), await typed('Q21')], [5000, 6, '=(P20*2)*1000', 8000]), `Numbers from Excel multiply the ones that are there, and empty cells change nothing: ${JSON.stringify([await typed('P20'), await typed('Q20'), await words('P21'), await typed('Q21')])}`)
  await put('', '<table><col><col style="display:none"><col><tr><td>1</td><td>2</td><td>3</td></tr><tr style="display:none"><td>4</td><td>5</td><td>6</td></tr><tr><td>7</td><td>8</td><td>9</td></tr></table>'); await inAnotherWay('P24', { ticks: ['Only the rows and columns that show'] })
  test(same([await typed('P24'), await typed('Q24'), await typed('P25'), await typed('Q25'), await typed('R24')], [1, 3, 7, 9, undefined]), 'Only the rows and columns that show come from another program')
  await seed([{ edit: 'setCells', at: 'Model!P28', values: [[10, '=P28*3']] }]); await quiet(page)
  const late = (milliseconds) => page.evaluate((n) => { globalThis.host.answerAfter(n) }, milliseconds), inAnotherWorkbook = async (address) => { await keys(page, 'Escape'); await goTo(page, address); await keys(page, 'Mod+v'); await page.waitForTimeout(200) }
  await late(8_000); await goTo(page, 'P28'); await page.keyboard.type('11'); await keys(page, 'Enter'); await copy('Q28'); const old = await clip(); await inAnotherWorkbook('P32')
  test(old.text === '30 (out of date)' && /data-ao-state="out_of_date"/.test(old.html) && !/x:num/.test(old.html), `A number that is out of date says so on the clipboard: ${JSON.stringify(old.text)}`)
  test(await page.locator('dialog').count() === 1 && (await question()).includes('30 (out of date)') && await typed('P32') === undefined, `Pasting it as a number asks first: ${await page.locator('dialog').count() === 1 ? await question() : 'no question'}`)
  await page.getByRole('button', { name: 'Paste anyway' }).click(); await quiet(page); for (let i = 0; i < 100 && await typed('P32') === undefined; i++) await page.waitForTimeout(200); test(await typed('P32') === 30, `After a yes it is the number ${await typed('P32')}`)
  await late(8_000); await goTo(page, 'P34'); await page.keyboard.type('=P28*4'); await keys(page, 'Enter'); await copy('P34'); const none = await clip(); await inAnotherWorkbook('P36')
  test(none.text === '#N/A' && /data-ao-state="missing"/.test(none.html) && await page.locator('dialog').count() === 1 && await page.getByRole('button', { name: 'Paste anyway' }).count() === 0, `A missing result is never a number, and is not pasted: ${JSON.stringify(none.text)}`)
  await keys(page, 'Escape'); await late(5); for (let i = 0; i < 100 && await page.evaluate(() => globalThis.host.view().waiting) > 0; i++) await page.waitForTimeout(200); test(await typed('P36') === undefined, 'Nothing came of it')
  await seed([{ edit: 'setInputRule', range: 'Model!P40:P44', rule: { allow: 'formula', formula: '=P40>0' } }]); await quiet(page); await goTo(page, 'P40'); await page.keyboard.type('-1'); await keys(page, 'Enter'); await page.waitForTimeout(150)
  test(await page.locator('dialog').count() === 1 && await typed('P40') === undefined, 'A rule with a formula of its own keeps -1 out'); await keys(page, 'Escape'); await page.waitForTimeout(80); await keys(page, 'Escape')
  await goTo(page, 'P40'); await page.keyboard.type('4'); await keys(page, 'Enter'); await quiet(page); await put('-5\n6\n-7'); await paste('P41'); const told = await page.locator('.ao-notice').textContent()
  test(await typed('P40') === 4 && await typed('P41') === -5 && told.includes('P41') && told.includes('P43') && !told.includes('P42,'), `Pasted values go in, as in Excel, and the person hears which ones break a rule: ${told}`)
  await goTo(page, 'O40:P41'); await page.keyboard.type('-3'); await keys(page, `${mod}+Enter`); await quiet(page); await page.waitForTimeout(80); const many = await page.locator('.ao-notice').textContent(); test(many.includes('P40') && many.includes('P41'), `One text into many cells says so too: ${many}`)
}
async function menus(page) {
  const { length } = await page.evaluate(() => globalThis.host.received), last = async (n = 1) => (await received(page)).slice(-n), button = (name) => page.getByRole('button', { name, exact: true }).click(), item = (name) => page.getByRole('menuitem', { name, exact: true }).filter({ visible: true }).click()
  await goTo(page, 'C6:H6'); await page.getByLabel('Number format').selectOption({ label: 'Multiple' }); await quiet(page); test((await last())[0].numberFormat === '0.0"x"', 'A number format from the list')
  await page.getByRole('button', { name: /^Show more digits/ }).click(); await quiet(page); test(/0\.00/.test((await last())[0].numberFormat), `More digits sends ${(await last())[0].numberFormat}`)
  await button('Borders'); await item('Above, and double below'); await quiet(page); test(same((await last())[0], { edit: 'setStyle', range: 'Model!C6:H6', borders: { top: 'thin', bottom: 'double' } }), 'Borders from the menu')
  await goTo(page, 'A23'); await button('Insert and delete'); await item('Insert rows above'); await quiet(page); test((await last())[0].edit === 'insertRows', 'Rows are put in above the chosen one')
  await goTo(page, 'E7'); await button('View'); await item('Unfreeze'); await quiet(page); test((await last())[0].frozenRows === 0, 'Unfreeze from the View menu')
  await page.getByRole('tab', { name: 'Deals' }).dblclick(); await page.getByLabel('Name of this sheet').fill('Buyers'); await page.keyboard.press('Enter'); await quiet(page); test(await page.getByRole('tab', { name: 'Buyers' }).count() === 1 && same((await last())[0], { edit: 'renameSheet', sheet: 'Deals', name: 'Buyers' }), 'A tab gets another name, and shows it')
  await page.getByRole('tab', { name: 'Buyers' }).click(); await goTo(page, 'A2'); await keys(page, 'Mod+Shift+l'); await quiet(page); test((await last())[0].edit === 'setFilter', 'The shortcut puts filter buttons on the table')
  await goTo(page, 'B1'); await keys(page, 'Alt+ArrowDown'); await page.waitForTimeout(60); const under = (await page.getByRole('dialog', { name: 'Filter' }).boundingBox()).y - (await page.locator('.ao-grid').boundingBox()).y; test(Math.abs(under - 42) <= 2, `The filter menu opens under its button, at ${under.toFixed(0)}`); await page.getByRole('dialog', { name: 'Filter' }).getByLabel('Everything').click(); await page.getByRole('dialog', { name: 'Filter' }).getByLabel('North').click(); await page.getByRole('button', { name: 'Apply' }).click(); await quiet(page); await page.waitForTimeout(150)
  const seen = Object.keys(await seenCells(page)).filter((at) => at.startsWith('A')); test(same(seen, ['A1', 'A2', 'A4']), `The filter leaves ${seen.join(', ')}`)
  await goTo(page, 'C2'); await keys(page, 'Shift+F10'); const choices = await page.getByRole('menu', { name: 'Cells' }).getByRole('menuitem').count(); test(choices > 5, `Shift and F10 open the menu of the cell, with ${choices} choices`); await keys(page, 'Escape')
  await page.getByRole('button', { name: 'Add a sheet' }).click(); await quiet(page); test(await page.getByRole('tab').count() === 4, 'A new sheet appears at once')
  await page.getByRole('tab', { name: 'Model' }).click(); await page.mouse.click(...await onSheet(page, 'E', 8), { button: 'right' }); await item(/^Trace this cell/); await page.getByRole('button', { name: 'Trace the chosen cell' }).click(); await quiet(page); const inputs = await page.getByRole('region', { name: 'It uses' }).getByRole('button').count(); test(inputs === 2, `The trace lists ${inputs} cells that the growth uses`)
  test((await page.evaluate(() => globalThis.host.received)).length > length, 'Everything went through the host')
}
async function together(page) {
  const ben = { id: 'u_ben', name: 'Ben', colour: '#c2410c', connection: 'ben' }, place = await page.evaluate(() => globalThis.host.lastHere)
  await goTo(page, 'D6'); await page.waitForTimeout(250); const here = await page.evaluate(() => globalThis.host.lastHere); test(here !== '' && here !== place, 'The others are told where I am')
  await goTo(page, 'D7'); await page.waitForTimeout(250); const below = await page.evaluate(() => globalThis.host.lastHere); await goTo(page, 'D6'); await page.waitForTimeout(250)
  await page.evaluate(() => { for (const key of ['ArrowDown', 'F2']) document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })) }); await page.waitForTimeout(250); test(below !== here && await page.evaluate(() => globalThis.host.lastHere) === below, 'The others are told where I am also when I type before the next picture'); await page.keyboard.press('Escape')
  const before = await picture(page); await goTo(page, 'A1'); await page.waitForTimeout(100); await page.evaluate(([who, at]) => { globalThis.host.others([{ ...who, place: at }]) }, [ben, here]); await page.waitForTimeout(200); const marked = await page.evaluate(() => globalThis.host.view().people.length); test(marked === 1 && !before.equals(await picture(page)), 'Another person is drawn at their cell')
  await goTo(page, 'F9'); await page.waitForTimeout(250); const there = await page.evaluate(() => globalThis.host.lastHere); await goTo(page, 'A1'); await nameGoes(page, { canvas: '.ao-grid canvas', here, there }, test)
  await page.evaluate(([who, at]) => { globalThis.host.others([{ ...who, place: at }], [[at, who]]) }, [ben, here]); await goTo(page, 'D6'); await page.keyboard.type('9'); await page.waitForTimeout(250)
  const asked = await page.locator('dialog').textContent().catch(() => ''); test(/else is typing|Ben/.test(asked), `Typing in a cell that Ben holds asks what to do: ${asked.slice(0, 80)}`)
  await page.keyboard.press('Escape'); await page.evaluate(() => { globalThis.host.others([]) })
  await page.evaluate(() => { globalThis.host.answerAfter(400) }); await goTo(page, 'E18'); await page.keyboard.type('20'); await page.keyboard.press('Enter'); await page.waitForTimeout(200)
  const during = await seenCells(page); await goTo(page, 'E5'); await page.waitForTimeout(40); const says = await page.locator('[role=status]').first().textContent(), waits = await page.evaluate(() => globalThis.host.view().waiting); await quiet(page); await page.waitForTimeout(600); await page.waitForTimeout(150); const after = await seenCells(page)
  test(during.E18 === '20.0%' && during.E5.trim() === '491.4' && after.E5.trim() === '546.0', `A typed input shows at once, its result keeps the old number until the answer: ${during.E5.trim()}, then ${after.E5.trim()} (${waits} waiting, said: ${says.slice(0, 60)})`)
  await page.evaluate(() => { globalThis.host.answerAfter(5); globalThis.host.online(false) }); await goTo(page, 'J4'); await page.keyboard.type('77'); await page.keyboard.press('Enter'); await page.waitForTimeout(250); test((await seenCells(page)).J4 === '77' && /offline|connect/i.test(await page.locator('.ao-sheet-foot').textContent()), 'Without a connection typing goes on, and the status line says so')
  await page.evaluate(() => { globalThis.host.online(true) }); await quiet(page); test((await keptCells(page, 'Model')).some(([at, typed]) => at === 'J4' && typed === 77), 'It is saved when the connection is back')
  await page.evaluate(() => { globalThis.host.other([{ edit: 'setCells', at: 'Model!J5', values: [['From Ben']] }]) }); await page.waitForTimeout(250); test((await seenCells(page)).J5 === 'From Ben', 'What another person types appears')
}
async function early(from) {
  const { page, close } = await from.open()
  try {
    await page.evaluate(async () => { const open = globalThis.openFixture('large'); globalThis.found = []; const look = () => { const said = /Calculating [^.]*?results?/.exec(document.querySelector('.ao-sheet-foot')?.textContent ?? '')?.[0]; if (said !== undefined && !globalThis.found.includes(said)) globalThis.found.push(said); requestAnimationFrame(look) }; look(); await open; globalThis.host.answerAfter(2_500) })
    await page.keyboard.press('ArrowRight'); await page.keyboard.type('5'); await page.keyboard.press('Enter'); await page.waitForTimeout(2_000); const seen = await page.evaluate(() => globalThis.found)
    test(seen.length > 0, `An edit in the first moment of a large file marks the results that wait for it: ${seen.join(', ') || 'nothing said'}`)
  } finally { await close() }
}
async function changedByOthers(page) {
  const other = async (...edits) => { await page.evaluate((list) => { globalThis.host.other(list) }, edits); await quiet(page); await page.waitForTimeout(60) }, undone = async () => { await page.evaluate(() => { globalThis.host.otherUndoes() }); await quiet(page); await page.waitForTimeout(60) }
  const bar = async () => (await page.locator('.ao-formula').textContent()).replace('\u200b', ''), sums = () => page.locator('.ao-sums').textContent(), panel = () => page.locator('.ao-panel').textContent(), tabs = async () => (await page.getByRole('tab').allTextContents()).join(' '), open = async (menu, item) => { await page.getByRole('button', { name: menu, exact: true }).click(); await page.getByRole('menuitem', { name: item }).filter({ visible: true }).first().click(); await quiet(page) }
  const follows = async (what, look, edits) => { const before = await look(); await other(...edits); const during = await look(); await undone(); const after = await look(); test(during !== before && after === before, `${what}: "${String(before).slice(-40)}", another person changes it to "${String(during).slice(-40)}" and takes it back`); return during }
  const set = (at, ...row) => ({ edit: 'setCells', at: `Model!${at}`, values: [row] })
  await goTo(page, 'D5'); await follows('The formula bar shows a number', bar, [set('D5', 999)])
  await goTo(page, 'E5'); await follows('The formula bar shows a formula', bar, [{ edit: 'insertRows', before: 'Model!18', count: 1 }]); await follows('The formula bar follows the name of a sheet', bar, [{ edit: 'setCells', at: 'Model!E5', values: [['=Deals!C2']] }]); await other({ edit: 'setCells', at: 'Model!E5', values: [['=Deals!C2']] }); await follows('A sheet with a new name in the formula bar', bar, [{ edit: 'renameSheet', sheet: 'Deals', name: 'Buyers' }])
  await goTo(page, 'D5:D6'); await follows('The sums in the status line', sums, [set('D5', 999)])
  await goTo(page, 'C20'); await follows('The name box', () => nameBox(page), [{ edit: 'setName', name: 'Share_of_costs', means: '=Model!$C$20' }])
  await follows('The tabs after another name', tabs, [{ edit: 'renameSheet', sheet: 'Deals', name: 'Buyers' }]); await follows('The tabs after another order', tabs, [{ edit: 'moveSheet', sheet: 'Notes', position: 1 }]); await follows('The tabs after a new sheet', tabs, [{ edit: 'addSheet', name: 'Fresh' }])
  await follows('The colour of a tab', async () => page.getByRole('tab', { name: 'Deals' }).getAttribute('style').then((x) => (x ?? '') === '' ? 'none' : x), [{ edit: 'setSheetView', sheet: 'Deals', tabColour: '#C00000' }])
  await goTo(page, 'D6'); await follows('The bold button', () => page.getByRole('button', { name: /^Bold/ }).getAttribute('aria-pressed'), [{ edit: 'setStyle', range: 'Model!D6', font: { bold: true } }]); await follows('The number format in the toolbar', () => page.getByLabel('Number format').inputValue(), [{ edit: 'setStyle', range: 'Model!D6', numberFormat: '0.0"x"' }])
  await follows('The copy for screen readers', async () => JSON.stringify(await seenCells(page)), [set('D6', 3.5)])
  await keys(page, 'Mod+1'); await follows('The sample in the format panel', () => page.getByLabel('How the cell looks').textContent(), [set('D6', 7.25)]); await follows('The code in the format panel', () => page.getByLabel('Format code').inputValue(), [{ edit: 'setStyle', range: 'Model!D6', numberFormat: '0.000' }]); await follows('The size in the format panel', () => page.getByLabel('Size', { exact: true }).inputValue(), [{ edit: 'setStyle', range: 'Model!D6', font: { size: 18 } }])
  await open('Formulas', 'Names'); await follows('The list of names', panel, [{ edit: 'setName', name: 'Rate', means: '=Model!$E$18' }]); await other({ edit: 'setName', name: 'Rate', means: '=Model!$E$18' }); await follows('What a name means after rows went in above', panel, [{ edit: 'insertRows', before: 'Model!3', count: 2 }])
  await open('View', 'Page setup'); await other({ edit: 'setPageSetup', sheet: 'Model', printArea: 'Model!A1:H20' }); await follows('The print area after rows went in above', panel, [{ edit: 'insertRows', before: 'Model!3', count: 2 }]); await follows('The paper direction', () => page.getByLabel('Direction').inputValue(), [{ edit: 'setPageSetup', sheet: 'Model', direction: 'landscape' }])
  await goTo(page, 'C11'); await open('Insert and delete', 'Comment'); await follows('A note in the comments panel', () => page.getByLabel('Write a note').inputValue(), [{ edit: 'setNote', cell: 'Model!C11', text: 'Checked by Ben' }]); await follows('The comments', panel, [{ edit: 'addComment', at: 'Model!D7', text: 'Is this right?' }]); await other({ edit: 'addComment', at: 'Model!D7', text: 'Is this right?' }); await follows('Where a comment sits after rows went in above', panel, [{ edit: 'insertRows', before: 'Model!3', count: 2 }])
  await follows('The list of names beside the name box', () => page.getByRole('menu', { name: 'Names in this file', includeHidden: true }).textContent(), [{ edit: 'setName', name: 'Second_rate', means: '=Model!$E$18' }])
  await open('Formulas', 'Trace'); await goTo(page, 'E7'); await page.getByRole('button', { name: 'Trace the chosen cell' }).click(); await page.waitForTimeout(200); const traced = async () => (await panel()).replace('The file has changed since this list was madeLook again', '')
  await follows('A result in the trace panel', traced, [set('D6', 3.5)]); await follows('The formula in the trace panel', traced, [{ edit: 'setCells', at: 'Model!E7', values: [['=E5*E6*2']] }]); await follows('The place of a traced cell after rows went in above', traced, [{ edit: 'insertRows', before: 'Model!3', count: 2 }])
  await open('Formulas', 'Check the sheet'); await page.getByRole('button', { name: /^Check / }).first().click(); await page.waitForTimeout(300); const before = await panel(); await other(set('D6', 3.5)); test(before !== await panel() && (await panel()).includes('The file has changed since'), 'The checks panel says that the file has changed since'); await undone()
  await keys(page, 'Mod+f'); test(await page.getByLabel('Find', { exact: true }).first().isVisible(), 'The find keys work while the keys are in a panel'); await page.getByLabel('Find', { exact: true }).first().fill('455'); await keys(page, 'Enter'); await page.waitForTimeout(300); await other(set('D5', 3.5)); test((await panel()).includes('The file has changed since'), 'The find panel says that the file has changed since'); await keys(page, 'Enter'); await page.waitForTimeout(300); test((await panel()).includes('Not found'), 'and finds again when asked'); await undone()
  const mayChange = async () => [await page.getByRole('button', { name: /^Bold/ }).isEnabled(), await page.getByRole('button', { name: 'Add a sheet' }).count() === 1, await page.locator('textarea.ao-sheet-field').evaluate((field) => !field.readOnly), await page.getByRole('tab', { name: 'Model' }).getAttribute('draggable') === 'true', await page.getByRole('button', { name: 'Replace all' }).evaluate((b) => !b.disabled)]
  const able = await mayChange(); await page.evaluate(() => { globalThis.host.becomes('viewer') }); await page.waitForTimeout(60); const viewer = await mayChange(); await page.evaluate(() => { globalThis.host.becomes('owner') }); await page.waitForTimeout(60); test(able.every((x) => x) && viewer.every((x) => !x) && (await mayChange()).every((x) => x), `A person who may only look from now on cannot change anything, until they may again: ${able} then ${viewer}`)
  await page.getByRole('tab', { name: 'Deals' }).click(); await goTo(page, 'A1'); await other({ edit: 'setFilter', range: 'Deals!A1:C6', columns: [] }); const menu = async () => { await goTo(page, 'B1'); await keys(page, 'Alt+ArrowDown'); await quiet(page); const says = await page.getByRole('dialog', { name: 'Filter' }).textContent(); await keys(page, 'Escape'); return says }
  await follows('The values in the filter menu', menu, [{ edit: 'setCells', at: 'Deals!B3', values: [['East']] }])
}
async function widths() {
  const wrong = []
  for (const width of [2000, 1440, 1360, 1280, 1180, 1050, 900, 760]) await open('small', async (page) => {
    const { over, shown } = await page.evaluate(() => { const bar = document.querySelector('.ao-sheet-bar'); return { over: bar.scrollWidth - bar.clientWidth, shown: [...bar.querySelectorAll('button')].filter((b) => b.checkVisibility() && b.closest('[popover]') === null).length } })
    await page.mouse.click(...await onSheet(page, 'D', 8)); const more = page.getByRole('button', { name: 'More', exact: true }); let lacks = []
    if (await more.isVisible()) { await more.click(); await page.waitForTimeout(80); const inMenu = (await page.getByRole('menu', { name: 'More' }).getByRole('menuitem').or(page.getByRole('menu', { name: 'More' }).getByRole('menuitemcheckbox')).filter({ visible: true }).allTextContents()).join('|'); lacks = [['Wrap text', /^Wrap text/], ['Percent', /^Percent/], ['Align right', /^Align$/]].filter(([item]) => !inMenu.includes(item)); for (const [item, button] of [...lacks]) if (await page.getByRole('button', { name: button }).first().isVisible()) lacks = lacks.filter(([x]) => x !== item) }
    if (over > 0 || lacks.length > 0) wrong.push(`${width} px: ${over} px too wide, missing ${lacks.map(([x]) => x).join(', ') || 'nothing'}`); else console.log(`           ${width} px: ${shown} buttons in the bar`)
  }, { width })
  test(wrong.length === 0, wrong.length === 0 ? 'The toolbar fits at eight widths, and what does not fit is in the menu at its end' : wrong.join('; '))
}
async function speed(page) {
  const scroll = await page.evaluate(async () => { const el = document.querySelector('.ao-grid-scroll'), took = [], frame = () => new Promise((go) => requestAnimationFrame(go)); await frame(); await frame(); let last = performance.now(); for (let i = 0; i < 300; i++) { el.scrollTop += 137; await frame(); const now = performance.now(); took.push(now - last); last = now } return took })
  const sorted = [...scroll].sort((a, b) => a - b), rate = 1000 * scroll.length / scroll.reduce((a, b) => a + b), late = scroll.filter((ms) => ms > 25).length
  test(rate > 58 && late <= 3, `Scrolling 100,000 cells with formats: ${rate.toFixed(0)} pictures a second, 95 of 100 within ${sorted[285].toFixed(1)} ms, ${late} of 300 late`)
  await page.evaluate(() => { document.querySelector('.ao-grid-scroll').scrollTop = 0; globalThis.times = []; document.querySelector('textarea.ao-sheet-field').addEventListener('keydown', () => { const from = performance.now(); requestAnimationFrame(() => { const port = new MessageChannel(); port.port1.onmessage = () => { globalThis.times.push(performance.now() - from) }; port.port2.postMessage('') }) }, true) })
  await page.waitForTimeout(400); await goTo(page, 'B2'); await page.evaluate(() => { globalThis.times = [] })
  const took = async (go) => { await page.evaluate(() => { globalThis.times = [] }); await go(); await page.waitForTimeout(100); const list = (await page.evaluate(() => globalThis.times)).sort((a, b) => a - b); return { middle: list[list.length >> 1], most: list.at(-1), count: list.length } }
  const says = ({ middle, most, count }) => `${middle.toFixed(0)} ms in the middle, ${most.toFixed(0)} at most, ${count} keys`
  const arrows = await took(async () => { for (let i = 0; i < 30; i++) { await page.keyboard.press('ArrowDown'); await page.waitForTimeout(35) } }); test(arrows.count === 30 && arrows.most < 50, `An arrow key until the picture is there: ${says(arrows)}`)
  const letters = await took(async () => { for (let i = 0; i < 10; i++) { await page.keyboard.type('12'); await page.waitForTimeout(20); await page.keyboard.press('Enter'); await page.waitForTimeout(60) } }); test(letters.count === 30 && letters.most < 100, `Typing and Enter until the picture is there: ${says(letters)}`)
}
async function growth() {
  const { page, close } = await served.open('small')
  try {
    const cdp = await page.context().newCDPSession(page), look = async () => { for (let i = 0; i < 3; i++) await cdp.send('HeapProfiler.collectGarbage'); const { nodes, jsEventListeners } = await cdp.send('Memory.getDOMCounters'); const { usedSize } = await cdp.send('Runtime.getHeapUsage'); return { nodes, listeners: jsEventListeners, kb: Math.round(usedSize / 1024) } }
    const again = async (times) => { for (let i = 0; i < times; i++) { await page.evaluate(async () => { globalThis.close(); await new Promise((go) => setTimeout(go, 20)); await globalThis.openFixture('small'); globalThis.hosts = [...(globalThis.hosts ?? []), new WeakRef(globalThis.host)]; await new Promise((go) => setTimeout(go, 120)) }); await page.mouse.click(400, 300); await page.keyboard.type('=SU'); await page.keyboard.press('Escape'); await page.keyboard.press('Escape') } await page.evaluate(() => { globalThis.close() }); await page.waitForTimeout(300); const now = await look(), kept = await page.evaluate(() => globalThis.hosts.filter((host) => host.deref() !== undefined).length); await page.evaluate(() => globalThis.openFixture('small')); await page.waitForTimeout(200); return { ...now, kept } }
    const a = await again(20), b = await again(20), c = await again(20), least = (of) => Math.min(b[of] - a[of], c[of] - b[of]), grew = { nodes: least('nodes'), listeners: least('listeners'), kb: least('kb') }
    test(grew.nodes <= 5 && grew.listeners <= 0 && c.kept <= 1 && grew.kb < 600, `After opening and closing 60 times: ${c.kept} of 60 workbooks still in memory; each 20 times add at least ${grew.nodes} elements, ${grew.listeners} listeners and ${grew.kb} KB (nearly all of it code that Chrome made faster)`)
    await page.waitForTimeout(500); const before = await page.evaluate(() => { globalThis.drawn = 0; const pen = CanvasRenderingContext2D.prototype, { fillRect } = pen; pen.fillRect = function (...box) { globalThis.drawn++; return fillRect.apply(this, box) }; return 0 }); await page.waitForTimeout(1_000); test(await page.evaluate(() => globalThis.drawn) === before, 'Nothing is drawn while nobody touches anything')
  } finally { await close() }
}
async function files() {
  const names = (await readdir(fileURLToPath(new URL('../../../test-files/', import.meta.url)))).filter((name) => name.endsWith('.xlsx')), counts = { opened: 0, sheets: 0, errors: 0, slowest: 0 }
  for (const name of names) {
    const { page, errors, close } = await served.open()
    try {
      const from = Date.now(); await page.evaluate((what) => globalThis.openFixture(what), name); await page.waitForTimeout(200); counts.slowest = Math.max(counts.slowest, Date.now() - from); counts.opened++
      for (const tab of (await page.getByRole('tab').all()).slice(0, 12)) { await tab.click(); counts.sheets++; await page.evaluate(async () => { const el = document.querySelector('.ao-grid-scroll'), frame = () => new Promise((go) => requestAnimationFrame(go)); for (let i = 0; i < 12; i++) { el.scrollTop += 300; el.scrollLeft += 120; await frame() } }) }
    } finally { counts.errors += errors.length; await close() }
  }
  test(counts.opened === names.length && counts.errors === 0, `${counts.opened} of ${names.length} real workbooks open, ${counts.sheets} sheets scrolled, ${counts.errors} errors, the slowest took ${(counts.slowest / 1000).toFixed(1)} s`)
}
const mistakes = [
  { what: 'a formula bar that works out its text from the living workbook', file: 'formula-bar.tsx', from: "usePart(view.followers, 'state', () => wordsOfCell(view.book, view.sheet, view.look.choice.active))", to: 'wordsOfCell(view.book, view.sheet, look.choice.active)', find: (page) => changedByOthers(page) },
  { what: 'sums that are not asked for again', file: 'status-line.tsx', from: "usePart(view.followers, 'totals', () => view.totals.now)", to: 'view.totals.now', find: (page) => changedByOthers(page) },
  { what: 'Control and an arrow that go one cell', file: 'grid-keys.ts', from: 'jump ? edgeOfData(ground, from, way) : stepTo(ground, from, way)', to: 'stepTo(ground, from, way)', find: (page) => moving(page) },
  { what: 'a menu that opens over the cell', file: 'sheet-view.ts', from: 'const at = { x, y: y + height }', to: 'const at = { x, y }', find: (page) => menus(page) },
  { what: 'a text field that has the focus after a dialog and no caret', file: 'draw/src/editor/hooks/text-field.ts', from: 'element.setSelectionRange(element.selectionStart, element.selectionEnd)', to: 'element.blur', find: (page) => keysBack(page) },
]
async function plantedMistakes() {
  for (const { what, find, ...mistake } of mistakes) {
    const wrong = await servePage(mistake), { page, errors, close } = await wrong.open('small')
    planted = []
    page.setDefaultTimeout(4_000)
    try { await page.evaluate(() => { globalThis.host.answerAfter(5) }); await find(page) } catch (error) { planted = [...planted, error.message.split('\n')[0]] } finally { await close(); await wrong.close() }
    const found = [...planted, ...errors]
    planted = undefined
    test(found.length > 0, found.length > 0 ? `A planted mistake is found, ${what}: ${found[0].slice(0, 120)}` : `Nobody noticed ${what}`)
  }
}
const { rules, typingRules, charts, model, living, percentages, keysBack, reach, stillTabs, chartPlace } = panelChecks({ test, quiet, goTo, keys, received, keptCells, seenCells })
const groups = {
  register: async () => {
    await open('empty', async (page) => {
      await goTo(page, 'A1')
      await keys(page, 'Mod+F3')
      await page.getByRole('button', { name: 'Register function', exact: true }).click()
      for (const [field, value] of [['Package', 'Sales'], ['Function name', 'Gross'], ['Parameters', 'price number, units number'], ['Expression', '=ROUND(price*units,2)']]) await page.getByRole('textbox', { name: field, exact: true }).fill(value)
      await page.getByRole('button', { name: 'Register', exact: true }).click()
      await quiet(page)
      test((await received(page)).at(-1)?.name === 'AO_Sales_Gross_v1', 'N05 the editor registers a typed version')
      await goTo(page, 'A1')
      await page.keyboard.type('=AO_Sales_Gross_v1(7.25,3)')
      await page.keyboard.press('Enter')
      await quiet(page)
      await page.locator('[role=gridcell][id$="-r1c1"]').filter({ hasText: /^21\.75$/ }).waitFor({ state: 'attached' })
      test((await seenCells(page)).A1 === '21.75', 'N05 the registered function calculates in the editor')
    })
  },
  query: async () => {
    await open('empty', async (page) => {
      const put = async (address, value) => { await goTo(page, address); await page.keyboard.type(value); await page.keyboard.press('Enter'); await quiet(page) }
      await put('A1', 'West')
      await put('A2', 'East')
      await put('A3', 'West')
      await put('B1', '10')
      await put('B2', '12')
      await put('B3', '5')
      await put('D1', '=QUERY(A1:B3,"select A,sum(B) group by A order by sum(B) desc")')
      const initial = await seenCells(page)
      test(initial.D1 === 'West' && initial.E1 === '15' && initial.D2 === 'East' && initial.E2 === '12', 'N05 the editor spills two grouped totals')
      await put('B2', '20')
      const after = await seenCells(page)
      test(after.D1 === 'East' && after.E1 === '20' && after.D2 === 'West' && after.E2 === '15', 'N05 editing a source changes both ranks')
      await keys(page, 'Mod+z')
      await quiet(page)
      test(same(await seenCells(page), initial), 'N05 undo restores the original spill')
    })
  },
  ledger: async () => {
    console.log('Real keys and clicks, compared after every step with a ledger that shares no code with the editor')
    for (const seed of process.argv[3]?.split(',').map(Number) ?? [11, 12, 13]) { const r = await walk(served, Number(process.argv[4] ?? 150), seed); test(r.what === undefined, r.what === undefined ? `${r.steps} steps from ${seed}: chosen cell, texts, formula bar and server agree, ${r.texts} texts read out of ${r.pictures} pictures are those of the ledger, and each picture equals the file opened anew` : `${r.what}, after ${r.did}`) }
  },
  keys: async () => { console.log('Keys'); await open('small', moving); await open('small', shortcuts); await open('small', typing) },
  clipboard: async () => { console.log('Copying and pasting'); await open('small', clipboard) },
  menus: async () => { console.log('Toolbar, menus, tabs and filters'); await open('small', menus) },
  panels: async () => { console.log('Rules, charts, tables and the tools of a model'); await open('small', rules); await open('small', typingRules); await open('small', charts, { width: 1880, height: 900 }); await open('small', model); await open('small', percentages); await open('small', keysBack); await open('small', reach); await open('small', stillTabs); await open('small', chartPlace, { width: 1880, height: 900 }) },
  living: async () => { console.log('Every place that shows something from the workbook, with the compiled editor, while another person changes it and takes it back'); await open('small', changedByOthers); await open('small', living, { width: 1880, height: 900 }) },
  speed: async () => { console.log('Speed'); await open('large', speed, { width: 1440, height: 900 }); await growth() },
  files: async () => { console.log('Real workbooks, only counted'); await files() },
  mistakes: async () => { console.log('Planted mistakes'); await plantedMistakes() },
  widths: async () => { console.log('Widths'); await widths() },
  old: async () => { console.log('Old numbers that only Excel can work out'); await open(withAddIn(), oldNumbers({ test, goTo, quiet })) },
  meanwhile: async () => { console.log('What somebody began, while another person changes the file'); await meanwhileChecks({ test, open, mod })(process.argv[3]) },
  together: async () => { console.log('Other people, waiting and no connection'); await open('small', together); await early(served) },
}
const served = await servePage()
try { for (const [name, go] of Object.entries(groups)) if (only === undefined || only === name) await go() } finally { await served.close() }
console.log(`${problems} problems`)
process.exitCode = problems > 0 ? 1 : 0
