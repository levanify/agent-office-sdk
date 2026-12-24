import { analysisCharts } from './specimens/analysis-charts.ts'
import { basicDecks } from './specimens/basic-decks.ts'
import { basicDocuments } from './specimens/basic-documents.ts'
import { calculationWorkbooks } from './specimens/calculation-workbooks.ts'
import { cellWorkbooks } from './specimens/cell-workbooks.ts'
import { chartWorkbooks } from './specimens/chart-workbooks.ts'
import { dataWorkbooks } from './specimens/data-workbooks.ts'
import { conditionWorkbooks } from './specimens/condition-workbooks.ts'
import { functionWorkbooks } from './specimens/function-workbooks.ts'
import { pageAndRuleWorkbooks } from './specimens/page-and-rule-workbooks.ts'
import { newerCharts } from './specimens/newer-charts.ts'
import { linkedWorkbooks } from './specimens/linked-workbooks.ts'
import { noteDocuments } from './specimens/note-documents.ts'
import { numberingDocuments } from './specimens/numbering-documents.ts'
import { featureDocuments } from './specimens/feature-documents.ts'
import { writerWorkbooks } from './specimens/writer-workbooks.ts'
import { writerDocuments } from './specimens/writer-documents.ts'
import { featureWorkbooks } from './specimens/feature-workbooks.ts'
import { readDocuments } from './specimens/read-documents.ts'
import { readWorkbooks } from './specimens/read-workbooks.ts'
import { reviewWorkbooks } from './specimens/review-workbooks.ts'
import { exchangeDecks } from './specimens/exchange-decks.ts'
import { fieldDocuments } from './specimens/field-documents.ts'
import { formulaWorkbooks } from './specimens/formula-workbooks.ts'
import { moreDecks } from './specimens/more-decks.ts'
import { moreDocuments } from './specimens/more-documents.ts'
import { structureWorkbooks } from './specimens/structure-workbooks.ts'
import { traps } from './specimens/traps.ts'
import type { Specimen } from './specimen.ts'

export const specimens: readonly Specimen[] = [
  ...basicDocuments,
  ...moreDocuments,
  ...featureDocuments,
  ...numberingDocuments,
  ...noteDocuments,
  ...fieldDocuments,
  ...basicDecks,
  ...moreDecks,
  ...exchangeDecks,
  ...cellWorkbooks,
  ...conditionWorkbooks,
  ...formulaWorkbooks,
  ...functionWorkbooks,
  ...calculationWorkbooks,
  ...linkedWorkbooks,
  ...readWorkbooks,
  ...structureWorkbooks,
  ...dataWorkbooks,
  ...writerDocuments,
  ...readDocuments,
  ...writerWorkbooks,
  ...featureWorkbooks,
  ...reviewWorkbooks,
  ...pageAndRuleWorkbooks,
  ...chartWorkbooks,
  ...analysisCharts,
  ...newerCharts,
  ...traps,
]
