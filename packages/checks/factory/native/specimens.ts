import { basicDecks } from './specimens/basic-decks.ts'
import { basicDocuments } from './specimens/basic-documents.ts'
import { cellWorkbooks } from './specimens/cell-workbooks.ts'
import { chartWorkbooks } from './specimens/chart-workbooks.ts'
import { dataWorkbooks } from './specimens/data-workbooks.ts'
import { formulaWorkbooks } from './specimens/formula-workbooks.ts'
import { structureWorkbooks } from './specimens/structure-workbooks.ts'
import type { Specimen } from './specimen.ts'

export const specimens: readonly Specimen[] = [...basicDocuments, ...basicDecks, ...cellWorkbooks, ...formulaWorkbooks, ...structureWorkbooks, ...dataWorkbooks, ...chartWorkbooks]
