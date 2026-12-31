import { Schema, type Result } from 'effect'
import { restrictedForm } from '../model/word-forms.ts'
import { structuredEquation } from '../model/equations.ts'
import { hasForeignHierarchy } from '../model/word-hierarchy.ts'
import { hasUnsupportedBoxes } from '../model/word-drawing.ts'
import { Margin } from '@office/draw'
import {
  bytesOfText,
  canonicalXml,
  child,
  elementsOf,
  everyElement,
  mapElements,
  notOffice,
  OfficePackage,
  reading,
  readXml,
  withAttributes,
  without,
  type Damage,
  type Element,
  type Relation,
} from '@office/ooxml'
import { Doc } from '../model/doc.ts'
import { blockNumbered, PartPath } from '../model/ids.ts'
import { contentTypes, relationTypes, type Part } from '../model/parts.ts'
import { seated } from '../model/story.ts'
import { hasChanges } from '../model/tracked.ts'
import { unmarkedNotes } from '../model/unmarked-changes.ts'
import { readComments } from './read-comments.ts'
import { openedLibrary } from './library-part.ts'
import { readOwnPart } from './own-part.ts'

export interface ReadDocument {
  readonly doc: Doc
  readonly notes: readonly string[]
}
const treeKinds: ReadonlySet<string> = new Set([
  relationTypes.styles,
  relationTypes.numbering,
  relationTypes.settings,
  relationTypes.footnotes,
  relationTypes.endnotes,
  relationTypes.header,
  relationTypes.footer,
  relationTypes.theme,
  relationTypes.glossary,
])
const macroDocument = 'application/vnd.ms-word.document.macroEnabled.main+xml'
const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships',
  usual = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const plainRelation = (r: Relation): Relation =>
  r.type.startsWith(strict)
    ? {
        ...r,
        type:
          usual +
          r.type
            .slice(strict.length)
            .replace('extendedProperties', 'extended-properties')
            .replace('customProperties', 'custom-properties'),
      }
    : r

export const documentFrom = (bytes: Uint8Array, title: string): Result.Result<ReadDocument, Damage> =>
  reading(() => readDocument(bytes, title))
export function readDocument(bytes: Uint8Array, title: string): ReadDocument {
  const pack = OfficePackage.open(bytes),
    start = pack.relations('').map(plainRelation),
    main = start.find((r) => r.type === relationTypes.document)?.target ?? 'word/document.xml',
    text = pack.text(main)
  if (text === undefined) notOffice('This file has no document in it')
  const isStrict = text.includes('http://purl.oclc.org/ooxml/'),
    parts = new Map<string, Part>(),
    originals = new Map<string, Uint8Array>()
  const trees = new Set([
    main,
    ...pack
      .relations(main)
      .map(plainRelation)
      .filter((r) => !r.external && treeKinds.has(r.type))
      .map((r) => r.target),
  ])
  const macros = pack.paths.some((p) => p.endsWith('vbaProject.bin'))
  let count = 0
  const next = () => blockNumbered(++count)
  for (const path of pack.paths) {
    if (path === '[Content_Types].xml' || /(^|\/)_rels\/[^/]*\.rels$/.test(path)) continue
    const data = pack.bytes(path),
      type = pack.contentType(path) ?? (path.endsWith('.xml') ? 'application/xml' : 'application/octet-stream')
    if (data === undefined) continue
    const relations = pack.relations(path).map(plainRelation)
    if (trees.has(path)) {
      const read = readXml(canonicalXml(pack.text(path) ?? '')),
        tree = isStrict ? usualForm(read) : read
      if (path === main && tree.name !== 'w:document') notOffice('This file has no document in it')
      if (path === main && elementsOf(tree).filter((e) => e.name === 'w:body').length > 1)
        notOffice('This file is damaged. Its text stands in more than one body')
      parts.set(path, {
        type: path === main ? (macros ? macroDocument : contentTypes.document) : type,
        relations,
        content: {
          kind: 'tree',
          tree:
            path === main || /^w:(hdr|ftr|footnotes|endnotes)$/.test(tree.name)
              ? seated(tree, next)
              : openedLibrary(tree),
        },
      })
      if (!isStrict) originals.set(path, data)
    } else
      parts.set(path, {
        type,
        relations,
        content: {
          kind: 'bytes',
          bytes: isStrict && path.endsWith('.xml') ? bytesOfText(canonicalXml(pack.text(path) ?? '')) : data,
        },
      })
  }
  parts.set('', { type: '', relations: start, content: { kind: 'bytes', bytes: new Uint8Array() } })
  const doc = new Doc({
    title,
    savedTitle: title,
    main: Schema.decodeUnknownSync(PartPath)(main),
    parts,
    originals,
    margin: new Margin(),
  })
  readOwnPart(doc)
  readComments(doc)
  return { doc, notes: notesFor(pack, doc, isStrict) }
}

const usualForm = (root: Element): Element =>
  mapElements(withAttributes(root, { 'w:conformance': undefined }), (e) =>
    child(e, 'w:cnfStyle') === undefined ? e : without(e, 'w:cnfStyle'),
  )

function notesFor(pack: OfficePackage, doc: Doc, isStrict: boolean): readonly string[] {
  const body = doc.body.container,
    names = new Set<string>(),
    notes: string[] = []
  for (const e of everyElement(body)) names.add(e.name)
  const type = pack.contentType(doc.main) ?? ''
  if (pack.paths.some((p) => p.startsWith('_xmlsignatures/')))
    notes.push('This file is digitally signed. An edit breaks the signature')
  if (type.includes('macroEnabled') || pack.paths.some((p) => p.endsWith('vbaProject.bin')))
    notes.push('This file has macros. They are kept and never run, and they may expect a layout that an edit changes')
  if (type.includes('template')) notes.push('This is a template. It is saved as a document')
  if (isStrict) notes.push('This file uses the strict form of the standard. It is saved in the usual form')
  if (hasChanges(body)) notes.push('This file has tracked changes. Pages show it as if all were accepted')
  notes.push(...unmarkedNotes(doc))
  if (names.has('w:altChunk')) notes.push('A part of this file is another file inside it, which is kept and not shown')
  if (names.has('w:object') || names.has('o:OLEObject'))
    notes.push('This file has embedded objects. They are kept and shown as a picture')
  if (
    (names.has('m:oMath') || names.has('m:oMathPara')) &&
    [...everyElement(body)].some(
      (p) =>
        p.name === 'w:p' &&
        doc
          .inline(p)
          .pieces.some(
            ({ node }) =>
              node.name.startsWith('m:') && !structuredEquation(node, (run) => doc.formatting.run(run, p).hidden),
          ),
    )
  )
    notes.push('This file has equations. They are kept, and shown as plain text')
  if ((names.has('wps:txbx') && hasUnsupportedBoxes(body)) || names.has('v:textbox'))
    notes.push('This file has text boxes. Plain Word text boxes with one run can be edited. Other text boxes are kept')
  if (names.has('dgm:relIds') && hasForeignHierarchy(doc))
    notes.push('This file has SmartArt. It is kept, and not drawn exactly')
  if (restrictedForm(doc)?.mode === 'unsupported')
    notes.push(
      'This file has Word protection that cannot be managed here. The settings are preserved and editing is blocked',
    )
  return notes
}
