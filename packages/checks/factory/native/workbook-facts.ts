import type { PlainElement } from '../../src/engines/plain-xml.ts'
import { chartFacts } from './chart-facts.ts'
import {
  attribute,
  child,
  children,
  columnName,
  elements,
  every,
  type Facts,
  flag,
  local,
  Noted,
  numberOf,
  Package,
  words,
  textOr,
} from './parts.ts'
import { cellColour, Styles } from './style-facts.ts'

const richText = (one: PlainElement | undefined): string => {
  const runs = children(one, 'r')
  return runs.length === 0 ? words(child(one, 't')) : runs.map((run) => words(child(run, 't'))).join('')
}

interface Place {
  readonly file: Package
  readonly path: string
  readonly sheet: PlainElement
  readonly name: string
}
function cells(noted: Noted, { sheet, name }: Place, shared: readonly string[], styles: Styles): void {
  for (const row of children(child(sheet, 'sheetData'), 'row')) {
    const its = name + ' row ' + attribute(row, 'r')
    noted.say(its + ' hidden', flag(attribute(row, 'hidden')))
    noted.say(its + ' level', numberOf(attribute(row, 'outlineLevel')) ?? 0)
    noted.say(its + ' closed', flag(attribute(row, 'collapsed')))
    if (flag(attribute(row, 'customHeight'))) noted.say(its + ' height', numberOf(attribute(row, 'ht')))
    for (const cell of children(row, 'c')) {
      const place = name + '!' + attribute(cell, 'r'),
        kind = attribute(cell, 't') ?? 'n',
        raw = child(cell, 'v'),
        formula = child(cell, 'f')
      if (formula !== undefined) {
        const text = words(formula)
        noted.say(place + ' formula in file', text === '' ? 'shared' : '=' + text)
        noted.say(place + ' formula kind', attribute(formula, 't') ?? 'normal')
        noted.say(place + ' formula range', attribute(formula, 'ref'))
      }
      if (kind === 'inlineStr') noted.say(place + ' value', richText(child(cell, 'is')))
      else if (raw !== undefined) {
        const text = words(raw)
        noted.say(
          place + ' value',
          kind === 's' ? shared[Number(text)] : kind === 'b' ? text === '1' : kind === 'n' ? Number(text) : text,
        )
      }
      noted.say(
        place + ' kind',
        raw === undefined && kind !== 'inlineStr'
          ? 'empty'
          : ({ n: 'number', b: 'boolean', e: 'error' }[kind] ?? 'text'),
      )
      styles.say(noted, place, attribute(cell, 's'))
    }
  }
}
function columns(noted: Noted, { sheet, name }: Place): void {
  for (const one of children(child(sheet, 'cols'), 'col'))
    for (let n = Number(attribute(one, 'min')); n <= Math.min(Number(attribute(one, 'max')), 60); n++) {
      const its = name + ' column ' + columnName(n)
      noted.say(its + ' hidden', flag(attribute(one, 'hidden')))
      noted.say(its + ' level', numberOf(attribute(one, 'outlineLevel')) ?? 0)
      noted.say(its + ' width', numberOf(attribute(one, 'width')))
    }
}
function view(noted: Noted, { sheet, name }: Place): void {
  const one = child(sheet, 'sheetViews', 'sheetView'),
    pane = child(one, 'pane'),
    settings = child(sheet, 'sheetPr')
  noted.say(name + ' zoom', numberOf(attribute(one, 'zoomScale')) ?? 100)
  noted.say(name + ' grid lines', attribute(one, 'showGridLines') !== '0')
  const frozen = attribute(pane, 'state')?.startsWith('frozen') === true
  noted.say(name + ' frozen rows', frozen ? (numberOf(attribute(pane, 'ySplit')) ?? 0) : 0)
  noted.say(name + ' frozen columns', frozen ? (numberOf(attribute(pane, 'xSplit')) ?? 0) : 0)
  noted.say(name + ' tab', cellColour(child(settings, 'tabColor')))
  noted.say(name + ' summary below', attribute(child(settings, 'outlinePr'), 'summaryBelow') !== '0')
}
function print(noted: Noted, { sheet, name }: Place): void {
  const page = child(sheet, 'pageSetup'),
    fit = flag(attribute(child(sheet, 'sheetPr', 'pageSetUpPr'), 'fitToPage')),
    marks = child(sheet, 'headerFooter')
  noted.say(name + ' direction', attribute(page, 'orientation') ?? 'default')
  noted.say(name + ' paper', numberOf(attribute(page, 'paperSize')))
  noted.say(name + ' pages wide', fit ? (numberOf(attribute(page, 'fitToWidth')) ?? 1) : 'as many as needed')
  noted.say(name + ' pages tall', fit ? (numberOf(attribute(page, 'fitToHeight')) ?? 1) : 'as many as needed')
  noted.say(name + ' scale', numberOf(attribute(page, 'scale')))
  noted.say(name + ' header', textOr(words(child(marks, 'oddHeader')), undefined))
  noted.say(name + ' footer', textOr(words(child(marks, 'oddFooter')), undefined))
  noted.say(
    name + ' row breaks',
    textOr(
      children(child(sheet, 'rowBreaks'), 'brk')
        .map((one) => attribute(one, 'id'))
        .join(' '),
      undefined,
    ),
  )
}
function rules(noted: Noted, { sheet, name }: Place, styles: Styles): void {
  noted.say(
    name + ' merged',
    textOr(
      children(child(sheet, 'mergeCells'), 'mergeCell')
        .map((one) => attribute(one, 'ref') ?? '')
        .sort()
        .join(' '),
      'none',
    ),
  )
  for (const one of every(sheet, 'dataValidation')) {
    const its = name + '!' + (attribute(one, 'sqref') ?? words(child(one, 'sqref'))) + ' input'
    noted.say(its + ' kind', attribute(one, 'type') ?? 'any')
    noted.say(its + ' test', attribute(one, 'operator') ?? 'between')
    noted.say(its + ' first', words(child(one, 'formula1')))
    noted.say(its + ' second', textOr(words(child(one, 'formula2')), undefined))
    noted.say(
      its + ' when wrong',
      flag(attribute(one, 'showErrorMessage')) ? (attribute(one, 'errorStyle') ?? 'stop') : 'nothing',
    )
    noted.say(its + ' text', attribute(one, 'error'))
  }
  for (const format of children(sheet, 'conditionalFormatting'))
    for (const one of children(format, 'cfRule')) {
      const its = name + '!' + attribute(format, 'sqref') + ' condition ' + attribute(one, 'priority')
      noted.say(its + ' kind', attribute(one, 'type'))
      noted.say(its + ' test', attribute(one, 'operator'))
      noted.say(its + ' formula', textOr(children(one, 'formula').map(words).join(' and '), undefined))
      noted.say(its + ' stops', flag(attribute(one, 'stopIfTrue')))
      noted.say(its + ' look', textOr(styles.difference(attribute(one, 'dxfId')), undefined))
      const [scale] = ['colorScale', 'dataBar', 'iconSet'].flatMap((kind) => children(one, kind))
      noted.say(its + ' icons', attribute(scale, 'iconSet'))
      noted.say(its + ' colours', textOr(children(scale, 'color').map(cellColour).join(' '), undefined))
      noted.say(
        its + ' thresholds',
        textOr(
          children(scale, 'cfvo')
            .map((at) => [attribute(at, 'type'), attribute(at, 'val')].filter((part) => part !== undefined).join(' '))
            .join(', '),
          undefined,
        ),
      )
    }
  for (const one of every(sheet, 'scenario'))
    noted.say(
      name + ' scenario ' + attribute(one, 'name'),
      children(one, 'inputCells')
        .map((cell) => attribute(cell, 'r') + ' ' + attribute(cell, 'val'))
        .join(', '),
    )
  const guard = child(sheet, 'sheetProtection')
  noted.say(name + ' protected', flag(attribute(guard, 'sheet')))
  noted.say(
    name + ' password',
    guard !== undefined && (attribute(guard, 'hashValue') ?? attribute(guard, 'password')) !== undefined,
  )
  noted.say(name + ' may format cells', guard !== undefined && attribute(guard, 'formatCells') === '0')
  noted.say(name + ' may insert rows', guard !== undefined && attribute(guard, 'insertRows') === '0')
  filter(noted, styles, name, child(sheet, 'autoFilter'))
}
function filter(noted: Noted, styles: Styles, place: string, one: PlainElement | undefined): void {
  noted.say(place + ' filter', attribute(one, 'ref'))
  for (const column of children(one, 'filterColumn')) {
    const values = every(column, 'filter').map((its) => attribute(its, 'val') ?? ''),
      tests = every(column, 'customFilter').map(
        (its) => (attribute(its, 'operator') ?? 'equal') + ' ' + attribute(its, 'val'),
      )
    const colour = child(column, 'colorFilter')
    noted.say(
      place + ' filter column ' + (Number(attribute(column, 'colId')) + 1),
      colour === undefined
        ? [...values, ...tests].join(' or ')
        : 'colour ' + styles.difference(attribute(colour, 'dxfId')),
    )
  }
}
function attached(noted: Noted, { file, path, sheet, name }: Place, styles: Styles): void {
  for (const one of children(child(sheet, 'hyperlinks'), 'hyperlink'))
    noted.say(
      name + '!' + attribute(one, 'ref') + ' link',
      file.target(path, attribute(one, 'id')) ?? '#' + attribute(one, 'location'),
    )
  for (const part of file.linked(path, 'comments'))
    for (const one of every(file.xml(part), 'comment'))
      noted.say(name + '!' + attribute(one, 'ref') + ' note', richText(child(one, 'text')))
  for (const part of file.linked(path, 'threadedComment'))
    for (const one of every(file.xml(part), 'threadedComment'))
      if (attribute(one, 'parentId') === undefined)
        noted.say(name + '!' + attribute(one, 'ref') + ' comment', words(child(one, 'text')))
      else noted.say(name + '!' + attribute(one, 'ref') + ' reply', words(child(one, 'text')))
  for (const part of file.linked(path, 'table')) {
    const table = file.xml(part),
      its = 'table ' + attribute(table, 'displayName')
    noted.say(its + ' range', name + '!' + attribute(table, 'ref'))
    noted.say(its + ' total rows', numberOf(attribute(table, 'totalsRowCount')) ?? 0)
    noted.say(its + ' style', attribute(child(table, 'tableStyleInfo'), 'name'))
    const all = children(child(table, 'tableColumns'), 'tableColumn')
    noted.say(its + ' columns', all.map((one) => attribute(one, 'name')).join(' | '))
    for (const one of all) {
      noted.say(
        its + '[' + attribute(one, 'name') + '] formula',
        textOr(words(child(one, 'calculatedColumnFormula')), undefined),
      )
      noted.say(its + '[' + attribute(one, 'name') + '] total', attribute(one, 'totalsRowFunction'))
    }
    filter(noted, styles, its, child(table, 'autoFilter'))
  }
  for (const group of every(sheet, 'sparklineGroup'))
    for (const one of every(group, 'sparkline'))
      noted.say(
        name + '!' + words(child(one, 'sqref')) + ' sparkline',
        (attribute(group, 'type') ?? 'line') + ' of ' + words(child(one, 'f')),
      )
}
function drawn(noted: Noted, { file, path, name }: Place): void {
  let charts = 0
  for (const part of file.linked(path, 'drawing'))
    for (const anchor of elements(file.xml(part))) {
      const known = every(anchor, 'cNvPr')[0],
        its = name + '/' + attribute(known, 'name'),
        from = child(anchor, 'from'),
        to = child(anchor, 'to'),
        corner = (at: PlainElement | undefined): string =>
          columnName(Number(words(child(at, 'col'))) + 1) + (Number(words(child(at, 'row'))) + 1)
      noted.say(its + ' from', from === undefined ? undefined : corner(from))
      noted.say(its + ' to', to === undefined ? undefined : corner(to))
      noted.say(its + ' kind', attribute(every(anchor, 'prstGeom')[0], 'prst'))
      noted.say(its + ' text', textOr(every(anchor, 't').map(words).join(''), undefined))
      for (const one of every(anchor, 'chart')) {
        const target = file.target(part, attribute(one, 'id'))
        if (target !== undefined) chartFacts(noted, file, target, name + ' chart ' + ++charts)
      }
    }
  noted.say(name + ' charts', charts)
}
export function workbookFacts(bytes: Uint8Array): Facts {
  const file = new Package(bytes),
    noted = new Noted(),
    main = file.main(),
    book = file.xml(main)
  const shared = children(file.xml(file.linked(main, 'sharedStrings')[0] ?? ''), 'si').map(richText),
    styles = new Styles(file.xml(file.linked(main, 'styles')[0] ?? ''))
  const sheets = children(child(book, 'sheets'), 'sheet')
  noted.say('sheets', sheets.map((one) => attribute(one, 'name')).join(' | '))
  noted.say('dates from 1904', flag(attribute(child(book, 'workbookPr'), 'date1904')))
  noted.say('structure protected', flag(attribute(child(book, 'workbookProtection'), 'lockStructure')))
  noted.say('loops', flag(attribute(child(book, 'calcPr'), 'iterate')))
  for (const one of children(child(book, 'definedNames'), 'definedName')) {
    const on = attribute(one, 'localSheetId'),
      where = on === undefined ? '' : attribute(sheets[Number(on)], 'name') + '!'
    noted.say('name ' + where + attribute(one, 'name'), words(one))
  }
  noted.say(
    'names shown',
    textOr(
      children(child(book, 'definedNames'), 'definedName')
        .filter((one) => !flag(attribute(one, 'hidden')))
        .map((one) => attribute(one, 'name'))
        .join(' '),
      'none',
    ),
  )
  noted.say('outside links', file.linked(main, 'externalLink').length)
  noted.say('pivots', file.names.filter((one) => /pivotTables\/[^/]+\.xml$/.test(one)).length)
  const places: Place[] = []
  for (const one of sheets) {
    const name = attribute(one, 'name') ?? '',
      path = file.target(main, attribute(one, 'id')),
      sheet = path === undefined ? undefined : file.xml(path)
    noted.say(name + ' state', attribute(one, 'state') ?? 'visible')
    if (path === undefined || sheet === undefined) continue
    const place = { file, path, sheet, name }
    noted.say(name + ' is', local(sheet.name))
    if (/^(chart|work)sheet$/.test(local(sheet.name))) places.push(place)
    if (local(sheet.name) !== 'worksheet') continue
    cells(noted, place, shared, styles)
    columns(noted, place)
    view(noted, place)
    print(noted, place)
    rules(noted, place, styles)
    attached(noted, place, styles)
  }
  for (const place of places) drawn(noted, place)
  return noted.facts
}
