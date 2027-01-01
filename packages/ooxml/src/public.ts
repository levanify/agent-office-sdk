export * from './xml/element.ts'
export { attempt, attemptOr } from './xml/attempt.ts'
export { broken, BrokenXml, damageInWords, NotAnOfficeFile, notOffice, reading, type Damage } from './xml/damage.ts'
export { readIfWhole, readXml, xmlFrom } from './xml/read.ts'
export { writeXml, escapeText, escapeValue } from './xml/write.ts'
export {
  OfficePackage,
  readTypes,
  relationsPath,
  resolvePath,
  relativePath,
  type Relation,
} from './package/office-package.ts'
export {
  openDocumentFiles,
  openDocumentNames,
  openDocumentSpace,
  packOpenDocument,
  type OpenDocumentFiles,
  type OpenDocumentKind,
  type OpenDocumentPart,
} from './package/open-document.ts'
export { isSigned, withoutSignature } from './package/signature.ts'
export { contentsOf, copyRecordIn, withCopyRecord } from './package/copy-record.ts'
export { sizesIn, type EntrySize } from './package/zip-entries.ts'
export { withoutChoices } from './xml/choices.ts'
export { cutOff, elementEnd, sheetDataEnd, tagEnd } from './xml/element-end.ts'
export { checkWhole } from './xml/whole.ts'
export { canonicalXml, namespaceOf } from './xml/canonical.ts'
export { SheetRows, lettersToNumber, type Span } from './check/sheet-rows.ts'
export {
  bytesOfText,
  bytesTogether,
  deflated,
  inflated,
  sizeWhenInflated,
  strictUtf8,
  textOfBytes,
  packFiles,
  unpackFiles,
  type PackedFile,
} from './xml/encoding.ts'
export { orderOf } from './check/shape-table.ts'
export { checkPackage } from './check/check-package.ts'
export { gainedFaults, type Gained } from './check/gained-faults.ts'
export { faultsInWords, faultsOfFile } from './check/faults-of-file.ts'
export { withWholeNumbers, wrongNumber } from './check/chart-numbers.ts'
export type { Fault, FaultKind } from './check/fault.ts'
export { AllowedNames, type NameDecisions, type TextRule } from './allowed/allowed-names.ts'
export {
  chartDecisions,
  chartStyleDecisions,
  diagramDecisions,
  drawingDecisions,
  newChartDecisions,
} from './allowed/drawing-names.ts'
export { nameForAll, textForAll } from './allowed/names-for-all.ts'
export { withoutUnseenTitles } from './allowed/unseen-titles.ts'
export {
  webCipher,
  type Bytes,
  type FileCipher,
  type HashName,
  type WebCryptography,
} from './protection/file-cipher.ts'
export { compoundFrom, isCompound, readCompound } from './protection/compound-file.ts'
export { writeCompound } from './protection/compound-writer.ts'
export { LockedFile } from './protection/password-key.ts'
export { lockFile, needsPassword, openLocked, unlockedFrom } from './protection/locked-file.ts'
export { base64, fromBase64 } from './xml/base64.ts'
