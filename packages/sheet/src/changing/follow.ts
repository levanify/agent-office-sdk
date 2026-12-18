import type { Axis } from '../model/axis.ts'
import type { Box } from '../model/address.ts'
import type { Area, Formula, FormulaPart, Reference, StoredFormula } from '../model/cell.ts'
import { loadFormula, storeFormula } from '../calculator/formula-text.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader } from '../model/workbook.ts'
import { areaIn, boxIn } from '../model/boxes.ts'

export interface Target { readonly sheet: SheetId; readonly area: Area }
export type Landed = Target | 'gone' | 'same'
export interface Follow {
  readonly sheet: SheetId
  readonly concerns: (area: Area) => boolean
  readonly lands: (area: Area, shape: Reference['shape']) => Landed
}

export function whenRowsGo(sheet: SheetId, axis: Axis<'RowKey'>, gone: (key: number) => boolean): Follow {
  return {
    sheet, concerns: (area) => gone(area.fromRow) || gone(area.toRow),
    lands: (area, shape) => {
      if (shape === 'cell') return gone(area.fromRow) ? 'gone' : 'same'
      const fromRow = axis.nearest(area.fromRow, 'down'), toRow = axis.nearest(area.toRow, 'up')
      return fromRow === undefined || toRow === undefined || (axis.positionOf(fromRow) ?? 0) > (axis.positionOf(toRow) ?? 0) ? 'gone' : { sheet, area: { ...area, fromRow, toRow } }
    },
  }
}
export function whenColumnsGo(sheet: SheetId, axis: Axis<'ColumnKey'>, gone: (key: number) => boolean): Follow {
  return {
    sheet, concerns: (area) => gone(area.fromColumn) || gone(area.toColumn),
    lands: (area, shape) => {
      if (shape === 'cell') return gone(area.fromColumn) ? 'gone' : 'same'
      const fromColumn = axis.nearest(area.fromColumn, 'down'), toColumn = axis.nearest(area.toColumn, 'up')
      return fromColumn === undefined || toColumn === undefined || (axis.positionOf(fromColumn) ?? 0) > (axis.positionOf(toColumn) ?? 0) ? 'gone' : { sheet, area: { ...area, fromColumn, toColumn } }
    },
  }
}
export function whenCellsMove(sheet: SheetReader, to: SheetReader, map: (box: Box, shape: Reference['shape']) => Box | 'gone' | undefined, concerned: Box): Follow {
  return {
    sheet: sheet.id, concerns: (area) => { const box = boxIn(sheet, area); return box !== undefined && box.fromRow <= concerned.toRow && box.toRow >= concerned.fromRow && box.fromColumn <= concerned.toColumn && box.toColumn >= concerned.fromColumn },
    lands: (area, shape) => {
      const box = boxIn(sheet, area), next = box === undefined || shape === 'rows' || shape === 'columns' ? undefined : map(box, shape)
      if (next === undefined) return 'same'
      const landed = next === 'gone' ? undefined : areaIn(to, next)
      return landed === undefined ? 'gone' : { sheet: to.id, area: landed }
    },
  }
}

export function followFormula(formula: Formula, home: SheetId, follow: Follow, newHome: SheetId = home): Formula | undefined {
  const parts = formula.parts.map((part): FormulaPart => {
    if (typeof part === 'string') return part
    const on = part.sheet ?? home, landed = on === follow.sheet && part.lastSheet === undefined && follow.concerns(part.area) ? follow.lands(part.area, part.shape) : 'same'
    if (landed === 'gone') return '#REF!'
    const sheet = landed === 'same' ? on : landed.sheet, named = part.sheet === undefined && sheet === newHome ? undefined : sheet
    return landed === 'same' && named === part.sheet ? part : { ...part, sheet: named, area: landed === 'same' ? part.area : landed.area }
  })
  return parts.some((part, i) => part !== formula.parts[i]) ? { ...formula, parts: joinedText(parts) } : undefined
}
export function onOther(reference: Reference, from: SheetReader, to: SheetReader): Reference {
  const box = boxIn(from, reference.area), area = box === undefined ? undefined : areaIn(to, box), was = reference.area
  return area === undefined || area.fromRow === was.fromRow && area.toRow === was.toRow && area.fromColumn === was.fromColumn && area.toColumn === was.toColumn ? reference : { ...reference, area }
}
export function joinedText(parts: readonly FormulaPart[]): readonly FormulaPart[] {
  const out: FormulaPart[] = []
  for (const part of parts) {
    const before = out.at(-1)
    if (typeof part === 'string' && typeof before === 'string') out[out.length - 1] = before + part; else out.push(part)
  }
  return out
}
export function followStored(stored: StoredFormula, home: SheetId, follow: Follow): StoredFormula {
  if (!stored.text.includes('`')) return stored
  const next = followFormula(loadFormula(stored), home, follow)
  return next === undefined ? stored : storeFormula(next)
}
export const usesSheet = (formula: Formula, home: SheetId, sheet: SheetId): boolean => formula.parts.some((p) => typeof p !== 'string' && (p.sheet ?? home) === sheet)
