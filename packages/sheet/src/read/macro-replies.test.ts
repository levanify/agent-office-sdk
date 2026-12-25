import { isRefusal, type Role } from '@office/core'
import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { madeFile, opened, pathsIn, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { madeMacros } from '../file/made-macros.ts'
import { changedPlaces } from './changed-places.ts'
import { readSheet } from './read-workbook.ts'

const code = `Option Explicit
' Range("Z9") in a comment does not count
Public Sub Refresh(ByVal quiet As Boolean)
    Dim ws As Worksheet
    Set ws = Worksheets("Inputs")
    ws.Range("B4").Value = ws.Range("B3").Value
    With Sheets("Output")
        .Range("C10:D12").Copy
        .Cells(20, 2).Value = Range("Growth").Value
    End With
End Sub
Private Function Twice(x As Double) As Double
    Twice = x * 2
    Debug.Print "It's Range(""A1"")"
End Function`
const model = (bytes: Uint8Array): OpenSheet =>
  openSheet(
    saveSnapshot(
      opened(
        madeFile({
          sheets: [
            { name: 'Inputs', before: '<sheetPr codeName="Sheet1"/>', rows: '<row r="3"><c r="B3"><v>7</v></c></row>' },
            { name: 'Output', rows: '<row r="10"><c r="C10"><v>1</v></c></row>' },
          ],
          workbook: {
            type: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
            after: '<definedNames><definedName name="Growth">Inputs!$B$3</definedName></definedNames>',
            relations:
              '<Relationship Id="m" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
          },
          parts: { 'xl/vbaProject.bin': bytes },
        }),
      ),
    ),
  )
const read = (file: OpenSheet, place?: string, role: Role = 'editor') => {
  const found = readSheet(file.reader, { what: 'macros', place, after: undefined, limit: 100, role })
  if (isRefusal(found)) throw new Error(JSON.stringify(found))
  return found
}
const both = madeMacros(
  { Module1: code, Tidy: 'Sub Tidy()\n    Sheet1.Range("B3").ClearContents\nEnd Sub' },
  { documents: ['Sheet1'] },
)
const notesAfter = (
  file: OpenSheet,
  edit: Readonly<Record<string, unknown>> & { readonly edit: string },
): readonly string[] => {
  const recorded = done(file.request([edit], contextOf(), atNine))
  return changedPlaces(file.reader, recorded, { read: new Set(), most: 20 }).notes.filter((n) => n.startsWith('Macros'))
}

describe('macros of a workbook', () => {
  it('F06 lists the modules, what is in them and the cells they use, and never runs them', () => {
    const { macros, notes } = read(model(both))
    expect(macros).toEqual([
      expect.objectContaining({ module: 'Sheet1', lines: 0, procedures: [] }),
      {
        module: 'Module1',
        kind: 'module',
        lines: 15,
        procedures: [
          { name: 'Refresh', kind: 'Sub', line: 3 },
          { name: 'Twice', kind: 'Function', line: 12 },
        ],
        touches: ['Inputs!B4', 'Inputs!B3', 'Output!C10:D12', 'Growth', 'Output!B20'],
      },
      expect.objectContaining({ module: 'Tidy', touches: ['Inputs!B3'] }),
    ])
    expect(notes?.join(' ')).toContain('We never run macros')
  })
  it('F06 shows the code of the module or procedure that is named', () => {
    expect(read(model(both), 'module1').macros).toMatchObject([{ module: 'Module1', code }])
    expect(read(model(both), 'Twice').macros?.map((m) => m.module)).toEqual(['Module1'])
    expect(
      readSheet(model(both).reader, { what: 'macros', place: 'Nothing', after: undefined, limit: 9, role: 'editor' }),
    ).toMatchObject({ refused: 'invalid' })
  })
  it('F06 does not show code that its author locked, and says so when it cannot read a project', () => {
    const locked = read(model(madeMacros({ Module1: code }, { locked: true })), 'Module1')
    expect(locked.macros?.[0]?.code).toBeUndefined()
    expect(locked.notes?.join(' ')).toContain('locked this code with a password')
    for (const broken of [Uint8Array.of(1, 2, 3), both.subarray(0, 900), both.map((b, i) => (i > 1_600 ? b ^ 85 : b))])
      expect(read(model(broken)).notes).toEqual([
        'This workbook has macros that we cannot read. We keep them exactly as they are',
      ])
  })
  it('F10 warns when an edit moves cells that a macro uses by address, and keeps the macros as they are', () => {
    const file = model(both)
    expect(notesAfter(file, { edit: 'insertRows', before: 'Inputs!4', values: [[1]] })).toEqual([
      expect.stringContaining('Inputs!B4 in Module1.Refresh'),
    ])
    expect(notesAfter(file, { edit: 'insertRows', before: 'Inputs!30', values: [[1]] })).toEqual([])
    expect(notesAfter(file, { edit: 'setCells', at: 'Inputs!B3', values: [[8]] })).toEqual([])
    expect(pathsIn(written(file.reader).bytes)).toContain('xl/vbaProject.bin')
    expect(file.reader.keptPart('xl/vbaProject.bin')).toEqual(both)
  })
  it('F10 warns when a sheet that a macro names gets another name', () => {
    expect(notesAfter(model(both), { edit: 'renameSheet', sheet: 'Output', name: 'Results' })).toEqual([
      expect.stringContaining('names that are not in this workbook now: Output in Module1.Refresh'),
    ])
  })
})
