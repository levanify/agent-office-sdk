import { describe, expect, it } from 'vitest'
import { z } from 'zod'
import { scopeAt, specification, original as originalText } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

describe('expanded product inventory', () => {
  it('M04 keeps the original audit, extra goals, shared groups and partial extensions independently discoverable', async () => {
    const specs = await scopeAt(ourRepository)
    const count = (family: string): number => specs.filter((one) => one.family === family).length
    expect(count('Benchmark')).toBe(281)
    expect(count('Additional')).toBe(125)
    expect(count('Extension')).toBe(36)
    expect(count('Shared')).toBe(15)
    expect(count('Formula')).toBe(529)
    expect(count('Plot')).toBe(43)
    expect(count('Chart')).toBe(72)
    expect(new Set(specs.map((one) => one.id)).size).toBe(specs.length)
    const byId = new Map(specs.map((one) => [one.id, one]))
    for (const id of ['SH-42', 'FN-ODDFPRICE', 'FN-QUERY', 'TC01', 'CP10', 'DC10', 'XL07', 'CHAT-EDIT', 'WORK-H5']) {
      expect(byId.get(id)?.required).toEqual(expect.arrayContaining(['sdk', 'http', 'mcp', 'isolation', 'agent']))
    }
    expect(byId.get('FN-ODDFPRICE')?.parents).toContain('SH-42')
    expect(byId.get('TC01')?.parents).toContain('SL-32')
    expect(byId.get('B43')?.parents).toContain('GROUP-U01')
    expect(byId.get('SH-42')?.required).toContain('native')
  })
  it('M04 refuses a blank contract, invented route or self-certified completion', async () => {
    const [first] = await scopeAt(ourRepository)
    for (const patch of [{ inputs: ' ' }, { route: 'unknown' }, { acceptance: '' }, { ready: true }])
      expect(specification.safeParse({ ...first, ...patch }).success).toBe(false)
  })
})

it('M04 discovers every registered edit and action and refuses missing or stale command contracts', async () => {
  const { commands, drift } = await import('../../factory/expanded/commands.ts')
  const live = commands()
  expect(live.filter((one) => one.family === 'Lifecycle')).toHaveLength(14)
  const installed = live.filter((one) => one.family === 'Command')
  const fixed = z
    .array(specification)
    .parse(JSON.parse(await originalText(ourRepository, 'specifications.json')))
    .filter((row) => row.family === 'Command')
  const baseline = new Map(fixed.map((row) => [row.id, row.operation]))
  const edits = installed.filter((row) => baseline.has(row.id))
  expect(new Map(edits.map((row) => [row.id, row.operation]))).toEqual(baseline)
  const additional = installed.filter((row) => !baseline.has(row.id))
  expect(Object.fromEntries(additional.map((row) => [row.id, row.operation]))).toEqual({
    'CMD-DECK-ADD-INK': 'deck.edit.addInk',
    'CMD-DECK-APPLY-PROOFING': 'deck.edit.applyProofing',
    'CMD-DECK-COPY-FORMAT': 'deck.edit.copyFormat',
    'CMD-DECK-MOVE-PARAGRAPHS': 'deck.edit.moveParagraphs',
    'CMD-DECK-SET-BUILDS': 'deck.edit.setBuilds',
    'CMD-DECK-SET-DESIGN-LAYOUT': 'deck.edit.setDesignLayout',
    'CMD-DECK-SET-DIAGRAM': 'deck.edit.setDiagram',
    'CMD-DECK-SET-MEDIA': 'deck.edit.setMedia',
    'CMD-DECK-SET-MODEL-VIEW': 'deck.edit.setModelView',
    'CMD-DECK-SET-NAVIGATION': 'deck.edit.setNavigation',
    'CMD-DECK-SET-OBJECT': 'deck.edit.setObject',
    'CMD-DECK-SET-SECTION': 'deck.edit.setSection',
    'CMD-DECK-SET-SHAPE-PATH': 'deck.edit.setShapePath',
    'CMD-DECK-SET-SHOW': 'deck.edit.setShow',
    'CMD-DECK-SET-SLIDE-NUMBERS': 'deck.edit.setSlideNumbers',
    'CMD-DECK-SET-SLIDE-SIZE': 'deck.edit.setSlideSize',
    'CMD-DECK-SET-THEME': 'deck.edit.setTheme',
    'CMD-DOCUMENT-BOOKMARK': 'document.edit.bookmark',
    'CMD-DOCUMENT-BUILDING-BLOCK': 'document.edit.buildingBlock',
    'CMD-DOCUMENT-CONTROL': 'document.edit.control',
    'CMD-DOCUMENT-DIAGRAM': 'document.edit.diagram',
    'CMD-DOCUMENT-DRAWING': 'document.edit.drawing',
    'CMD-DOCUMENT-ENDNOTE': 'document.edit.endnote',
    'CMD-DOCUMENT-EQUATION': 'document.edit.equation',
    'CMD-DOCUMENT-FORM': 'document.edit.form',
    'CMD-DOCUMENT-POPULATE': 'document.edit.populate',
    'CMD-DOCUMENT-SET-SUBJECT-INDEX': 'document.edit.setSubjectIndex',
    'CMD-DOCUMENT-UPDATE-WORD-FIELDS': 'document.edit.updateWordFields',
    'CMD-PDF-BATES': 'pdf.edit.bates',
    'CMD-PDF-DELETE-PAGES': 'pdf.edit.deletePages',
    'CMD-PDF-EDIT-TEXT': 'pdf.edit.editText',
    'CMD-PDF-FILL': 'pdf.edit.fill',
    'CMD-PDF-FORM-FIELD': 'pdf.edit.formField',
    'CMD-PDF-HIGHLIGHT': 'pdf.edit.highlight',
    'CMD-PDF-IMAGE-CROP': 'pdf.edit.imageCrop',
    'CMD-PDF-IMAGE-ORDER': 'pdf.edit.imageOrder',
    'CMD-PDF-IMAGE-ROTATION': 'pdf.edit.imageRotation',
    'CMD-PDF-INK': 'pdf.edit.ink',
    'CMD-PDF-INSERT-IMAGE': 'pdf.edit.insertImage',
    'CMD-PDF-INSERT-PAGE': 'pdf.edit.insertPage',
    'CMD-PDF-MOVE-PAGES': 'pdf.edit.movePages',
    'CMD-PDF-PAGE-BOXES': 'pdf.edit.pageBoxes',
    'CMD-PDF-PAGE-FURNITURE': 'pdf.edit.pageFurniture',
    'CMD-PDF-REPLACE-TEXT': 'pdf.edit.replaceText',
    'CMD-PDF-REPLY-ANNOTATION': 'pdf.edit.replyAnnotation',
    'CMD-PDF-REVIEW-ANNOTATION': 'pdf.edit.reviewAnnotation',
    'CMD-PDF-ROTATE-PAGES': 'pdf.edit.rotatePages',
    'CMD-PDF-SET-IMAGE-BOUNDS': 'pdf.edit.setImageBounds',
    'CMD-PDF-SET-LAYER': 'pdf.edit.setLayer',
    'CMD-PDF-SET-PDF-LINK': 'pdf.edit.setPdfLink',
    'CMD-PDF-SET-TEXT-BOUNDS': 'pdf.edit.setTextBounds',
    'CMD-PDF-SET-TEXT-BOX': 'pdf.edit.setTextBox',
    'CMD-PDF-SET-TEXT-STYLE': 'pdf.edit.setTextStyle',
    'CMD-PDF-STAMP': 'pdf.edit.stamp',
    'CMD-PDF-STRIKE': 'pdf.edit.strike',
    'CMD-PDF-UNDERLINE': 'pdf.edit.underline',
    'CMD-PDF-WATERMARK': 'pdf.edit.watermark',
    'CMD-RECORDS-FREEZE-BASELINE': 'records.edit.freezeBaseline',
    'CMD-RECORDS-SET-DEPENDENCIES': 'records.edit.setDependencies',
    'CMD-SPREADSHEET-MOVE-CHART-TO-SHEET': 'spreadsheet.edit.moveChartToSheet',
    'CMD-SPREADSHEET-RANGE-POLICY': 'spreadsheet.edit.rangePolicy',
    'CMD-SPREADSHEET-RECORD-OPERATIONS': 'spreadsheet.edit.recordOperations',
    'CMD-SPREADSHEET-SET-CELL-WATCH': 'spreadsheet.edit.setCellWatch',
  })
  expect(installed).toHaveLength(306)
  expect(additional).toHaveLength(63)
  expect(edits.filter((one) => /^(spreadsheet|document|deck)\./.test(one.operation))).toHaveLength(189)
  const additions = [
    'board.edit.arrangeFrames',
    'board.edit.bindSheet',
    'board.edit.setCalendar',
    'board.edit.addBranch',
    'board.edit.moveBranch',
    'board.edit.addComment',
    'board.edit.replyToComment',
    'board.edit.editComment',
    'board.edit.resolveComment',
    'board.edit.deleteComment',
    'board.edit.bindRecords',
    'board.edit.setInkPoint',
    'board.edit.drawStroke',
    'board.edit.resizePicture',
    'board.edit.insertPicture',
    'board.edit.plotBoardTable',
    'board.edit.resizeBoardRow',
    'board.edit.setBoardCell',
    'board.edit.setBoardTable',
    'board.edit.insertDiagram',
    'board.edit.importDiagram',
    'board.edit.importFlow',
    'board.edit.resizeLane',
    'board.edit.styleFrame',
    'board.edit.hideFrame',
    'board.edit.stackFrame',
    'board.edit.connectFrames',
    'board.edit.reconnectFrames',
    'records.edit.addComment',
    'records.edit.replyToComment',
    'records.edit.editComment',
    'records.edit.resolveComment',
    'records.edit.deleteComment',
    'records.edit.moveRecord',
    'records.edit.collapseRecord',
    'records.edit.renameOption',
    'records.edit.syncRecord',
    'records.edit.createForm',
    'records.edit.reviseForm',
    'records.edit.submitForm',
    'records.edit.createRelation',
    'records.edit.setLinks',
    'records.edit.setCalculations',
  ]
  const original = edits.filter((one) => !additions.includes(one.operation))
  expect(original).toHaveLength(200)
  expect(original.filter((one) => !one.operation.startsWith('pdf.'))).toHaveLength(198)
  expect(
    edits
      .filter((one) => additions.includes(one.operation))
      .map((one) => one.operation)
      .sort(),
  ).toEqual(additions.sort())
  expect(
    edits
      .filter((one) => one.operation.startsWith('pdf.'))
      .map((one) => one.operation)
      .sort(),
  ).toEqual(['pdf.edit.setBookmarks', 'pdf.edit.setLinkTarget'])
  expect(edits).toHaveLength(243)
  expect(drift(live, live)).toEqual([])
  expect(drift(live, live.slice(1)).join(' ')).toContain('missing')
  expect(drift(live.slice(1), live).join(' ')).toContain('removed')
  expect(
    drift(
      live,
      live.map((one) => ({ ...one, outputs: 'anything' })),
    ).join(' '),
  ).toContain('changed')
})

it('M04 keeps every matching CSV edit under its product feature and its action', async () => {
  const specs = await scopeAt(ourRepository)
  const parents = new Map(specs.filter((s) => s.family === 'Command').map((s) => [s.operation, s.parents]))
  expect(parents.get('spreadsheet.edit.copySheet')).toEqual(expect.arrayContaining(['SH-01', 'ACTION-EDIT']))
  expect(parents.get('document.edit.setTextStyle')).toEqual(expect.arrayContaining(['DO-01', 'DO-02', 'ACTION-EDIT']))
  expect(parents.get('deck.edit.addSlide')).toEqual(expect.arrayContaining(['SL-01', 'ACTION-EDIT']))
  expect(parents.get('pdf.edit.setBookmarks')).toEqual(expect.arrayContaining(['PD-05', 'ACTION-EDIT']))
  expect(parents.get('pdf.edit.setLinkTarget')).toEqual(expect.arrayContaining(['PD-06', 'ACTION-EDIT']))
  const links = [...parents.values()].flatMap((ids) => ids.filter((id) => /^(SH|DO|SL)-/.test(id)))
  expect(links.length).toBeGreaterThanOrEqual(191)
  expect(new Set(links).size).toBeGreaterThanOrEqual(114)
})

it('M04 flags a missing or unlinked formula, a stale implementation claim and two names sharing one ID', async () => {
  const registry = await import('../../factory/expanded/commands.ts')
  expect(registry).toHaveProperty('formulaDrift')
  const names = ['STDEV.S', 'BITAND'],
    specs = ['FN-STDEV_S', 'FN-BITAND', 'FN-UNBUILT']
  expect(registry.formulaDrift(names, specs, specs.slice(0, 2))).toEqual([])
  expect(registry.formulaDrift(names, ['FN-BITAND'], ['FN-BITAND']).join(' ')).toContain('missing specification')
  expect(registry.formulaDrift(names, specs, ['FN-BITAND']).join(' ')).toContain('missing behavioral claim')
  expect(registry.formulaDrift(names, specs, specs).join(' ')).toContain('not installed')
  expect(registry.formulaDrift([...names, 'STDEV_S'], specs, specs.slice(0, 2)).join(' ')).toContain('ambiguous')
})

it('M04 binds discovery and every operation family to the policy in its plan row', async () => {
  const routes = (await scopeAt(ourRepository)).filter((spec) => spec.family === 'Route')
  expect(Object.fromEntries(routes.map(({ id, route }) => [id, route]))).toEqual({
    'ROUTE-ALL': 'fetch',
    'ROUTE-FETCH': 'fetch',
    'ROUTE-EDIT': 'edit',
    'ROUTE-JOB': 'job',
    'ROUTE-SESSION': 'session',
    'ROUTE-GOVERNED': 'governed',
  })
  for (const spec of routes) expect(spec.required).toEqual(expect.arrayContaining(['undo', 'redo']))
})

it('M04 refuses a session contract that claims the edit policy', () => {
  const contract = {
    id: 'ROUTE-SESSION',
    family: 'Route',
    operation: 'ROUTE-SESSION',
    parents: ['WORK-I2'],
    lines: [2137],
    purpose: 'Session contract',
    inputs: 'Scope',
    outputs: 'Lease',
    acceptance: 'Refuse expired leases',
  }
  expect(specification.safeParse({ ...contract, route: 'session' }).success).toBe(true)
  expect(specification.safeParse({ ...contract, route: 'edit' }).success).toBe(false)
})
