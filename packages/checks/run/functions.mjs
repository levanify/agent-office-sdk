import { execFileSync } from 'node:child_process'
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { bytesOfText, escapeText, OfficePackage, packFiles } from '@office/ooxml'
import { fileFormula, readFormula } from '../../sheet/src/calculator/formula-text.ts'
import { tokensIn } from '../../sheet/src/calculator/formula-tokens.ts'
import { functionNames } from '../../sheet/src/calculator/function-list.ts'
import { functionCells } from '../../sheet/src/calculator/function-cells.data.ts'
import { startCalculating } from '../../sheet/src/calculator/start-calculating.ts'
import { laterFunctions, sheetFunctions } from '../../sheet/src/calculator/later-functions.data.ts'
import { formulaText } from '../../sheet/src/file/read-formulas.ts'
import { readWorkbook } from '../../sheet/src/file/read-workbook.ts'
import { shownValue } from '../../sheet/src/model/cell.ts'
import { concerns, differences } from './function-calls/differences.mjs'
import { randomInputs } from './function-calls/random-inputs.mjs'

// bun --no-env-file --no-install packages/checks/run/functions.mjs [NAME or subject ...] [--all] [--answers file.xlsx] [--workbook file.xlsx] [--cases] [--seed number]
// Writes a workbook with thousands of calls and no results, lets LibreOffice work it out and compares. --workbook keeps it, so that Excel can work it out. --answers reads such a file instead of asking LibreOffice. --cases writes the answers from outside into calculator/<subject>-cases.data.ts, and with --answers into calculator/excel-cases.data.ts.
// A person with Excel does this: --workbook calls.xlsx, open it in Excel, calculate, save, and then --answers calls.xlsx --cases. Only a file that Excel itself saved is taken, with the same calls in the same places.
const asked = process.argv.slice(2),
  flag = (name) => {
    const at = asked.indexOf(name)
    return at < 0 ? undefined : asked.splice(at, 2)[1]
  },
  has = (name) => {
    const at = asked.indexOf(name)
    return at >= 0 && asked.splice(at, 1).length > 0
  }
const characterSet = flag('--character-set') ?? 'windows-1252'
if (!['mac-roman', 'windows-1252'].includes(characterSet))
  throw new Error('Choose mac-roman or windows-1252 for --character-set')
console.log(`CHAR and CODE use ${characterSet}`)
const answersFrom = flag('--answers'),
  keepWorkbook = flag('--workbook'),
  seed = Number(flag('--seed') ?? 20_261_219),
  showAll = has('--all'),
  writeCases = has('--cases')
const office = '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  folder = new URL('./function-calls/', import.meta.url),
  formulaColumn = 'Z',
  closeEnough = 1e-12
const subjects = []
for (const file of readdirSync(folder)
  .filter((f) => f.endsWith('.mjs') && !/^(differences.*|random-inputs|choices)/.test(f))
  .sort()) {
  const { calls, onlyInExcel, separate } = await import(new URL(file, folder)),
    subject = file.replace('.mjs', '')
  for (const [name, formulas] of [
    ...Object.entries(calls(randomInputs(seed))),
    ...(answersFrom === undefined && keepWorkbook === undefined ? [] : Object.entries(onlyInExcel ?? {})),
  ])
    if ((asked.length === 0 && !separate) || asked.includes(name) || asked.includes(subject))
      subjects.push({ subject, name, formulas: [...new Set(formulas)] })
}
const all = subjects.flatMap(({ subject, name, formulas }) => formulas.map((formula) => ({ subject, name, formula })))
const ownNames = /\b(?:LAMBDA|LET)\(/,
  plainStored = (formula) =>
    formula
      .split('"')
      .map((part, i) =>
        i % 2 === 1
          ? part
          : part.replace(/([A-Z][A-Z0-9.]*)\(/g, (whole, name) =>
              sheetFunctions.has(name) ? `_xlfn._xlws.${whole}` : laterFunctions.has(name) ? `_xlfn.${whole}` : whole,
            ),
      )
      .join('"')
const anySheet = () => {
  const { book } = readWorkbook(workbookOf([]), { title: 'Empty', zone: 'UTC' }),
    [sheet] = book.sheets
  return { book, sheet, row: 1, column: 26 }
}
let where
function stored(formula) {
  if (!ownNames.test(formula)) return plainStored(formula)
  where ??= anySheet()
  return fileFormula(readFormula(`=${formula}`, where), where).replace(/^=/, '')
}
function cellXml(address, value) {
  if (value === null) return ''
  if (typeof value === 'object') return `<c r="${address}"><f>${escapeText(stored(value.formula))}</f></c>`
  if (typeof value === 'string' && value.startsWith('='))
    return `<c r="${address}"><f>${escapeText(stored(value.slice(1)))}</f></c>`
  return typeof value === 'number'
    ? `<c r="${address}"><v>${value}</v></c>`
    : typeof value === 'boolean'
      ? `<c r="${address}" t="b"><v>${value ? 1 : 0}</v></c>`
      : `<c r="${address}" t="inlineStr"><is><t xml:space="preserve">${escapeText(value)}</t></is></c>`
}
function workbookOf(formulas, date1904 = false) {
  const rows = new Map(),
    put = (address, xml) => {
      const row = Number(/\d+/.exec(address)[0])
      rows.set(row, [...(rows.get(row) ?? []), [address.replace(/\d+/, ''), xml]])
    }
  for (const [address, value] of Object.entries(functionCells)) put(address, cellXml(address, value))
  formulas.forEach((formula, i) =>
    put(
      `${formulaColumn}${i + 1}`,
      formula.startsWith('{') && formula.endsWith('}')
        ? `<c r="${formulaColumn}${i + 1}"><f t="array" ref="${formulaColumn}${i + 1}">${escapeText(stored(formula.slice(1, -1)))}</f></c>`
        : cellXml(`${formulaColumn}${i + 1}`, `=${formula}`),
    ),
  )
  const sheet = [...rows]
    .sort(([a], [b]) => a - b)
    .map(
      ([row, cells]) =>
        `<row r="${row}">${cells
          .sort(([a], [b]) => a.length - b.length || (a < b ? -1 : 1))
          .map(([, xml]) => xml)
          .join('')}</row>`,
    )
    .join('')
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    relations = 'http://schemas.openxmlformats.org/package/2006/relationships',
    office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const type = (path, name) =>
    `<Override PartName="${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${name}+xml"/>`
  return packFiles(
    [
      [
        '[Content_Types].xml',
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type('/xl/workbook.xml', 'sheet.main')}${type('/xl/worksheets/sheet1.xml', 'worksheet')}</Types>`,
      ],
      [
        '_rels/.rels',
        `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      ],
      [
        'xl/workbook.xml',
        `<workbook xmlns="${main}" xmlns:r="${office}"><workbookPr${date1904 ? ' date1904="1"' : ''}/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      ],
      [
        'xl/_rels/workbook.xml.rels',
        `<Relationships xmlns="${relations}"><Relationship Id="rId1" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      ],
      ['xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}"><sheetData>${sheet}</sheetData></worksheet>`],
    ].map(([path, text]) => ({ path, bytes: bytesOfText(head + text), squeeze: true })),
  )
}
const plain = (value) => (typeof value === 'object' && value !== null ? value.error : value)
const valuesIn = (book) => {
  const [sheet] = book.sheets
  return all.map((_, i) => plain(shownValue(sheet.cell(i + 1, 26))))
}
function ours(bytes) {
  const { book } = readWorkbook(bytes, { title: 'Calls', zone: 'UTC' })
  book.putCalculation({ ...book.calculation, characterSet, day: '2026-12-19T10:30:00' })
  const {
      workings: { cells },
    } = startCalculating(book),
    [sheet] = book.sheets,
    found = new Map()
  for (const node of cells.all)
    if (node.at.column === 26)
      found.set(
        node.at.row,
        node.state === 'calculated' || node.state === 'typed' ? plain(node.value) : `not worked out (${node.state})`,
      )
  return all.map((_, i) => found.get(i + 1) ?? plain(shownValue(sheet.cell(i + 1, 26))))
}
function fromOffice(bytes) {
  const place = mkdtempSync(join(tmpdir(), 'functions-')),
    profile = join(place, 'profile'),
    settings = join(profile, 'user')
  try {
    mkdirSync(settings, { recursive: true })
    writeFileSync(
      join(settings, 'registrymodifications.xcu'),
      '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>en-US</value></prop></item></oor:items>',
    )
    writeFileSync(join(place, 'calls.xlsx'), bytes)
    execFileSync(
      office,
      [
        `-env:UserInstallation=file://${profile}`,
        '--headless',
        '--convert-to',
        'xlsx',
        '--outdir',
        join(place, 'out'),
        join(place, 'calls.xlsx'),
      ],
      { stdio: 'ignore', timeout: 300_000 },
    )
    return readFileSync(join(place, 'out', 'calls.xlsx'))
  } finally {
    rmSync(place, { recursive: true, force: true })
  }
}
const near = (a, b, within) =>
  a === b ||
  (typeof a === 'number' &&
    typeof b === 'number' &&
    Math.abs(a - b) <=
      within *
        Math.max(
          Math.abs(a),
          Math.abs(b),
          within > closeEnough ? 1 : Math.abs(a) < 1e-9 && Math.abs(b) < 1e-9 ? 1e-3 : 0,
        ))
const bytes = workbookOf(
  all.map(({ formula }) =>
    /^(?:(?:SUM|MAX)\((?:ROW|COLUMN)|INDEX\(TRANSPOSE)\(/.test(formula) ? `{${formula}}` : formula,
  ),
)
if (keepWorkbook !== undefined) {
  writeFileSync(keepWorkbook, bytes)
  console.log(`${all.length} calls in ${keepWorkbook}`)
}
function fromExcel(path) {
  const answered = new Uint8Array(readFileSync(path)),
    by =
      /<(?:\w+:)?Application>([^<]*)</.exec(OfficePackage.open(answered).text('docProps/app.xml') ?? '')?.[1] ??
      'an unknown program'
  if (!/^Microsoft (?:Macintosh )?Excel$/.test(by))
    throw new Error(`Excel did not save ${path}. It was ${by}, so these are not the answers of Excel`)
  const calls = (file) => {
    const { book } = readWorkbook(file, { title: 'Calls', zone: 'UTC' }),
      [sheet] = book.sheets
    return all.map((_, i) => {
      const its = sheet.cell(i + 1, 26)?.formula
      return its === undefined ? 'nothing' : formulaText(its, { sheet, book, row: i + 1, column: 26 })
    })
  }
  const canonical = (formula) =>
    JSON.stringify(tokensIn(formula).map((token) => (token.kind === 'number' ? Number(token.text) : token)))
  const [asked, has] = [calls(bytes), calls(answered)],
    moved = asked.filter((f, i) => f !== has[i] && canonical(f) !== canonical(has[i])).length
  if (moved > 0)
    throw new Error(
      `${moved} of ${all.length} calls in ${path} are not the ones that this version asks. Make the workbook again with --workbook and the same --seed`,
    )
  return answered
}
if (keepWorkbook !== undefined && answersFrom === undefined) process.exit(0)
const mine = ours(bytes),
  theirs = valuesIn(
    readWorkbook(answersFrom === undefined ? fromOffice(bytes) : fromExcel(answersFrom), {
      title: 'Answers',
      zone: 'UTC',
    }).book,
  )
const rows = [],
  shown = [],
  agreed = new Map()
for (const { subject, name, formulas } of subjects) {
  const row = { name, calls: formulas.length, same: 0, known: 0, different: 0 }
  for (const formula of formulas) {
    const i = all.findIndex((c) => c.formula === formula && c.name === name),
      known =
        answersFrom === undefined
          ? differences.find((d) => d.when !== undefined && concerns(d, name) && d.when(formula, mine[i], theirs[i]))
          : undefined
    const within = differences.find((d) => d.within !== undefined && concerns(d, name))?.within ?? closeEnough,
      rough =
        typeof mine[i] === 'number' &&
        typeof theirs[i] === 'number' &&
        mine[i].toPrecision(12) !== theirs[i].toPrecision(12),
      answer = rough ? Number(theirs[i].toFixed(6)) : theirs[i]
    if (near(mine[i], theirs[i], within)) {
      row.same++
      if (!rough || Number(mine[i].toFixed(6)) === answer)
        agreed.set(`${subject}/${name}`, [
          ...(agreed.get(`${subject}/${name}`) ?? []),
          [rough ? `ROUND(${formula},6)` : formula, answer],
        ])
    } else if (known !== undefined) row.known++
    else {
      row.different++
      if (showAll || row.different <= 6) shown.push(`${formula}  we ${mine[i]}  they ${theirs[i]}`)
    }
  }
  rows.push(row)
}
console.table(rows)
for (const line of shown) console.log(line)
const total = (key) => rows.reduce((sum, row) => sum + row[key], 0),
  covered = new Set(rows.map((r) => r.name)),
  missing = functionNames().filter((n) => !covered.has(n))
console.log(
  `${total('calls')} calls of ${rows.length} functions: ${total('same')} the same, ${total('known')} where LibreOffice is known to differ from Excel, ${total('different')} different`,
)
if (asked.length === 0) console.log(`no calls yet: ${missing.join(' ')}`)
const spread = (list, most) =>
  list.filter(
    (_, i) =>
      Math.floor((i * most) / list.length) !== Math.floor(((i - 1) * most) / list.length) || list.length <= most,
  )
const text = (value) =>
  typeof value === 'string' ? `'${value.replaceAll('\\', '\\\\').replaceAll("'", "\\'")}'` : String(value)
function writeTable(table, entries) {
  const lines = entries.map(
    ([name, list]) =>
      `  '${name}': [\n${spread(
        list,
        answersFrom !== undefined || differences.some((d) => d.many === true && concerns(d, name)) ? 72 : 24,
      )
        .reduce((rows, [f, v]) => {
          const pair = `[${text(f)}, ${text(v)}]`,
            last = rows.at(-1)
          if (last === undefined || last.length + pair.length > 200) rows.push(pair)
          else rows[rows.length - 1] = `${last}, ${pair}`
          return rows
        }, [])
        .map((row) => `    ${row},\n`)
        .join('')}  ],\n`,
  )
  writeFileSync(
    new URL(`../../sheet/src/calculator/${table}-cases.data.ts`, import.meta.url),
    `export const ${table}Cases: Readonly<Record<string, readonly (readonly [formula: string, result: string | number | boolean])[]>> = {\n${lines.join('')}}\n`,
  )
}
const named = (wanted) => {
  const its = new Map()
  for (const [key, list] of agreed) {
    const [subject, name] = key.split('/')
    if (wanted === undefined || subject === wanted) its.set(name, [...(its.get(name) ?? []), ...list])
  }
  return [...its]
}
if (writeCases && answersFrom !== undefined) writeTable('excel', named(undefined))
else if (writeCases) for (const subject of new Set(subjects.map((s) => s.subject))) writeTable(subject, named(subject))
process.exitCode = total('different') > 0 ? 1 : 0
