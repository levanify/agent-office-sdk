import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import type { Element, Relation } from '@office/ooxml'
import { base64 } from './base64.ts'
import { SlotKey } from './ids.ts'
import type { Part } from './parts.ts'
import { KeptBytes, keptXml } from './steps.ts'
import { add } from './tree.ts'

export const sharing = (before: unknown, next: unknown, users: number) =>
  before === undefined
    ? { shared: Schema.decodeUnknownSync(Amount)(users) }
    : next === undefined
      ? { shared: Schema.decodeUnknownSync(Amount)(0) }
      : {}
export const stays = (before: unknown, next: unknown, users: number, shared: number | undefined): boolean =>
  shared !== undefined && before !== undefined && (next !== undefined || users > shared)
export const storedRelation = (r: Relation) => ({
  id: Schema.decodeUnknownSync(SlotKey)(r.id),
  type: Schema.decodeUnknownSync(UserText)(r.type),
  target: Schema.decodeUnknownSync(UserText)(r.target),
  external: r.external,
})
export const storedPart = (before: Part, tree: Element | undefined) => ({
  type: Schema.decodeUnknownSync(UserText)(before.type),
  relations: before.relations.map(storedRelation),
  ...(before.content.kind === 'bytes'
    ? { base64: Schema.decodeUnknownSync(KeptBytes)(base64(before.content.bytes)) }
    : { xml: keptXml(tree ?? before.content.tree) }),
})
export const withRelation = (
  relations: readonly Relation[],
  before: Relation | undefined,
  next: Relation | undefined,
): readonly Relation[] =>
  next === undefined
    ? relations.filter((r) => r !== before)
    : before === undefined
      ? [...relations, next]
      : relations.map((r) => (r === before ? next : r))
export const withSlot = (tree: Element, before: Element | undefined, next: Element | undefined): Element =>
  next === undefined
    ? { ...tree, children: tree.children.filter((c) => c !== before) }
    : before === undefined
      ? add(tree, next)
      : { ...tree, children: tree.children.map((c) => (c === before ? next : c)) }
