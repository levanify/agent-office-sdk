import { numberedTree, slideFieldValues } from '../model/slide-numbers.ts'
import { Schema } from 'effect'
import { ArtifactId } from '@office/core'
import { bytesOfText, packFiles, readXml, textOfBytes, unpackFiles, writeXml, type PackedFile } from '@office/ooxml'
import { Margin, StoredMargin } from '@office/draw'
import { sortedMargin } from './own-data.ts'
import { Deck, type DeckReader } from '../model/deck.ts'
import type { Part } from '../model/parts.ts'
import { Section, SlideEntry } from '../model/slides.ts'

const StoredPart = Schema.Struct({
  path: Schema.String,
  type: Schema.String,
  form: Schema.Literals(['bytes', 'tree']),
  loose: Schema.Boolean,
  from: Schema.optional(ArtifactId),
  relations: Schema.Array(
    Schema.Struct({
      id: Schema.String,
      type: Schema.String,
      target: Schema.String,
      external: Schema.Boolean,
      referenced: Schema.Boolean,
    }),
  ),
})
const Snapshot = Schema.Struct({
  version: Schema.Literal(1),
  title: Schema.String,
  savedTitle: Schema.String,
  main: Schema.String,
  slides: Schema.Array(SlideEntry),
  sections: Schema.Array(Section),
  parts: Schema.Array(StoredPart),
  margin: StoredMargin,
})
const readSnapshotText = Schema.decodeUnknownSync(Schema.fromJsonString(Snapshot))
const empty =
  /^image\/(png|jpeg|gif)|^video\/|^audio\/|openxmlformats-officedocument\.(spreadsheetml|wordprocessingml|presentationml)\.(sheet|document|presentation)$/

export function saveSnapshot(deck: DeckReader): Uint8Array {
  const counters = slideFieldValues(deck)
  const files: PackedFile[] = [],
    parts: (typeof StoredPart.Encoded)[] = []
  for (const path of [...deck.paths].sort()) {
    const part = deck.settled(path)
    if (part === undefined) continue
    const { content } = part,
      squeeze = !empty.test(part.type),
      name = String(parts.length)
    parts.push({
      path,
      type: part.type,
      form: content.kind,
      loose: part.loose,
      ...(part.from === undefined ? {} : { from: part.from }),
      relations: part.relations.map((r) => ({
        id: r.id,
        type: r.type,
        target: r.target,
        external: r.external,
        referenced: r.referenced,
      })),
    })
    const value = counters.get(path)
    files.push({
      path: `now/${name}`,
      bytes:
        content.kind === 'bytes'
          ? content.bytes
          : bytesOfText(writeXml(value === undefined ? content.tree : numberedTree(content.tree, value), false)),
      squeeze,
    })
    if (content.kind === 'tree' && content.original !== undefined)
      files.push({ path: `first/${name}`, bytes: content.original, squeeze })
    if (part.relationsFile !== undefined) files.push({ path: `links/${name}`, bytes: part.relationsFile, squeeze })
  }
  const state: typeof Snapshot.Encoded = {
    version: 1,
    title: deck.title,
    savedTitle: deck.savedTitle,
    main: deck.main,
    slides: deck.slides,
    sections: deck.sections,
    parts,
    margin: sortedMargin(deck.margin),
  }
  return packFiles([{ path: 'deck.json', bytes: bytesOfText(JSON.stringify(state)), squeeze: true }, ...files])
}
export function openSnapshot(bytes: Uint8Array): Deck {
  const files = unpackFiles(bytes),
    state = readSnapshotText(textOfBytes(files.get('deck.json') ?? new Uint8Array()))
  const parts = new Map(
    state.parts.map((stored, i): readonly [string, Part] => {
      const now = files.get(`now/${i}`) ?? new Uint8Array(),
        relationsFile = files.get(`links/${i}`)
      return [
        stored.path,
        {
          type: stored.type,
          relations: stored.relations,
          loose: stored.loose,
          ...(stored.from === undefined ? {} : { from: stored.from }),
          ...(relationsFile === undefined ? {} : { relationsFile }),
          content:
            stored.form === 'bytes'
              ? { kind: 'bytes', bytes: now }
              : { kind: 'tree', tree: readXml(textOfBytes(now)), original: files.get(`first/${i}`) },
        },
      ]
    }),
  )
  return new Deck({
    title: state.title,
    savedTitle: state.savedTitle,
    main: state.main,
    slides: state.slides,
    sections: state.sections,
    parts,
    margin: new Margin(state.margin),
  })
}
