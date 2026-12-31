import { Result, Schema } from 'effect'
import { readFileSync } from 'node:fs'
import * as ast from 'typescript/ast'
import { readAs, OpenArtifact, Recorded, actions, type ArtifactType, type SettleContext } from '@office/core'
import { expect, it } from 'vitest'
import { SourceTrees } from '../../factory/gate/source-tree.ts'
import {
  deckActions,
  docActions,
  sheetActions,
  deckControls,
  docControls,
  sheetControls,
  type Decisions,
} from './editor-actions.data.ts'
import { editCounts } from './edit-counts.data.ts'
import { inventory, problems, readCommands } from './editor-actions.ts'
import { trialsOfDecks, trialsOfDocuments, trialsOfSheets, type Trials } from './every-edit.ts'
import { players } from './histories.ts'

async function exercise<R, W extends R>(
  editor: 'sheet' | 'deck' | 'doc',
  routes: Decisions,
  controls: Decisions,
  {
    type,
    settle,
    shows,
  }: { readonly type: ArtifactType<string, R, W>; readonly settle: SettleContext; readonly shows: (r: R) => string },
  trials: Trials,
) {
  const found = await inventory(editor),
    registered = type.edits.map(({ name }) => name)
  const outside = editor === 'deck' ? ['rename', 'copyChart'] : ['rename']
  expect(problems(found, routes, controls, registered, outside)).toEqual([])
  expect(trials.missing).toEqual([])
  expect(found.buttons.size).toBeGreaterThan(0)
  expect([actions.edit.kind, actions.fetch.kind, actions.undo.kind]).toEqual(['writes', 'reads', 'writes'])
  for (const name of registered) {
    const trial = trials.all.find(({ edit }) => edit.edit === name)
    if (trial === undefined) throw Error('Missing real trial for ' + name)
    const { start, before, edit, context } = trial
    const file = new OpenArtifact(type, trials.starts[start] ?? new Uint8Array())
    expect(file.request(before, context, settle), name).not.toHaveProperty('refusal')
    const original = shows(file.reader)
    const input = Schema.decodeUnknownSync(actions.edit.input)({
      id: 'a_1',
      changeId: 'g1-test',
      baseRevision: 1,
      request: 'q_1',
      seen: ['seen'],
      edits: [edit],
    })
    const registeredEdit = type.listed(name)
    if (registeredEdit === undefined) throw Error('No public entry for ' + name)
    expect(
      Result.isSuccess(
        readAs(registeredEdit.input, Object.fromEntries(Object.entries(edit).filter(([key]) => key !== 'edit'))),
      ),
      name,
    ).toBe(true)
    const recorded = file.request(input.edits, context, settle, trial.guard)
    if ('refusal' in recorded) throw Error(name + ': ' + recorded.refusal.message)
    const delivered = Schema.decodeUnknownSync(Recorded)(JSON.parse(JSON.stringify(recorded)))
    expect(
      delivered.edits.map((entry) => entry.edit),
      name,
    ).toContain(name)
    const reopened = new OpenArtifact(type, file.save())
    const after = shows(file.reader)
    expect(shows(reopened.reader), name).toBe(after)
    reopened.takeBack(delivered)
    expect(shows(reopened.reader), name).toBe(original)
    reopened.replay(delivered)
    expect(shows(reopened.reader), name).toBe(after)
  }
  return [found.commands.length, registered.length]
}
it('T12 maps every Sheets command and exercises the public workbook edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]', async () => {
  expect(await exercise('sheet', sheetActions, sheetControls, players.spreadsheet, trialsOfSheets())).toEqual([
    106,
    editCounts.spreadsheet,
  ])
}, 30000)
it('T12 maps every Decks command and exercises the public slide edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]', async () => {
  expect(await exercise('deck', deckActions, deckControls, players.deck, trialsOfDecks())).toEqual([
    72,
    editCounts.deck,
  ])
}, 30000)
it('T12 maps every Docs command and exercises the public document edits after reopen [cap:ACTION-EDIT] [cap:ACTION-FETCH] [cap:ACTION-UNDO]', async () => {
  expect(await exercise('doc', docActions, docControls, players.document, trialsOfDocuments())).toEqual([
    77,
    editCounts.document,
  ])
}, 30000)
it('T12 rejects missing routes, unsupported controls and screen exclusions that hide file edits [cap:ACTION-EDIT]', async () => {
  const trees = new SourceTrees()
  try {
    const source = await trees.read(
      'commands.ts',
      `export const commands = {
      reset:{says:'Clear',needs:'clearCells',run:v=>v.edit([clear('A1')])},
      zoom:{says:'Zoom',run:v=>v.setZoom(1)}
    } as const`,
    )
    const commands = readCommands(source, 'sheet', new Map([['clear', 'clearCells']]))
    const found = {
      commands,
      buttons: new Set(['zoom']),
      hints: new Set(['clearCells']),
      called: new Set(['clearCells']),
      made: new Set(['clearCells']),
    }
    const routes = { reset: ['clearCells'], zoom: ['screen.zoom'] } as const
    expect(problems(found, routes, {}, ['clearCells'], [])).toEqual([])
    expect(problems(found, { zoom: routes.zoom }, {}, ['clearCells'], [])).toContain('Unmapped command reset')
    expect(problems(found, { ...routes, reset: ['screen.selection'] }, {}, ['clearCells'], [])).toContain(
      'Invalid screen exclusion reset',
    )
    expect(problems(found, routes, {}, [], [])).toContain('Unregistered edit clearCells')
    expect(problems(found, routes, {}, ['clearCells', 'newEdit'], [])).toContain('Unclassified edit newEdit')
    expect(problems(found, { ...routes, gone: ['clearCells'] }, {}, ['clearCells'], [])).toContain(
      'Missing command gone',
    )
    expect(problems({ ...found, called: new Set<string>() }, routes, {}, ['clearCells'], [])).toContain(
      'No editor use clearCells',
    )
    expect(problems(found, { ...routes, zoom: ['screen.navigation'] }, {}, ['clearCells'], [])).toContain(
      'Invalid screen exclusion zoom',
    )
    expect(problems({ ...found, buttons: new Set(['hidden']) }, routes, {}, ['clearCells'], [])).toContain(
      'Unmapped toolbar button hidden',
    )
    expect(problems({ ...found, hints: new Set(['mystery']) }, routes, {}, ['clearCells'], [])).toContain(
      'Unregistered edit mystery',
    )
    const spread = await trees.read('commands.ts', 'export const commands = { ...unreviewed }')
    expect(() => readCommands(spread, 'sheet', new Map())).toThrow(SyntaxError)
  } finally {
    await trees.close()
  }
})
it('T12 checks each presenter command against the public session input and rejects implicit control [cap:ACTION-SESSION]', async () => {
  const trees = new SourceTrees()
  try {
    const source = await trees.read(
      'presentation-session.ts',
      readFileSync(new URL('../../../deck/src/editor/presentation-session.ts', import.meta.url), 'utf8'),
    )
    const cases: string[] = []
    function read(node: ast.Node): void {
      if (ast.isSwitchStatement(node) && node.expression.getText() === 'command.action') {
        for (const branch of node.caseBlock.clauses) {
          if (ast.isDefaultClause(branch)) continue
          if (!ast.isStringLiteral(branch.expression)) throw new SyntaxError('Unexpected presenter branch')
          cases.push(branch.expression.text)
        }
      }
      node.forEachChild(read)
    }
    read(source)
    const controls = [
      ...['play', 'pause', 'loop', 'next', 'previous', 'black', 'show', 'exit', 'erase'].map((action) => ({ action })),
      { action: 'jump', slide: 'p_1' },
      { action: 'laser', x: 0.2, y: 0.7 },
      {
        action: 'ink',
        points: [
          { x: 0, y: 0 },
          { x: 0.5, y: 0.8 },
        ],
      },
    ]
    expect(cases.sort()).toEqual(controls.map(({ action }) => action).sort())
    const request = { id: 'a_1', changeId: 'g1-test' }
    for (const control of controls) {
      const command = { action: 'send', session: 's_1', sequence: 1, control }
      expect(Result.isSuccess(readAs(actions.session.input, { ...request, command })), control.action).toBe(true)
      expect(
        Result.isSuccess(readAs(actions.session.input, { ...request, command: { ...command, session: undefined } })),
      ).toBe(false)
    }
    const screen = { slide: 'p_1', black: false }
    expect(
      Result.isSuccess(
        readAs(actions.session.input, { ...request, command: { action: 'start', screen, allowControl: true } }),
      ),
    ).toBe(true)
    expect(Result.isSuccess(readAs(actions.session.input, { ...request, command: { action: 'start', screen } }))).toBe(
      false,
    )
  } finally {
    await trees.close()
  }
})
