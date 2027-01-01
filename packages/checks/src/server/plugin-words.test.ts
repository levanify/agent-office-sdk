import { readFile } from 'node:fs/promises'
import { giving, readAs, jsonSchema, actions } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { Result, Schema, SchemaAST } from 'effect'

const Field = giving({
  properties: Schema.optional(Schema.Record(Schema.String, Schema.Unknown)),
  enum: Schema.optional(Schema.Array(Schema.String)),
  'x-known': Schema.optional(Schema.Array(Schema.String)),
})
function fieldsOf(shape: unknown): readonly string[] {
  if (Array.isArray(shape)) return shape.flatMap(fieldsOf)
  if (typeof shape !== 'object' || shape === null) return []
  const its = readAs(Field, shape)
  return [
    ...Object.keys(Result.getOrUndefined(its)?.properties ?? {}),
    ...(Result.getOrUndefined(its)?.['x-known'] ?? []),
    ...Object.values(shape).flatMap(fieldsOf),
  ]
}
const codeIn = (text: string): readonly string[] => [...text.matchAll(/`([^`]+)`/g)].map((m) => m[1] ?? '')
async function skill(): Promise<string> {
  return readFile(new URL('../../../../plugin/skills/office/SKILL.md', import.meta.url), 'utf8')
}

describe('what the plugin tells Claude', () => {
  it('T01 names only actions, edits, inputs and replies that exist', async () => {
    const every = [sheet, deck, doc].flatMap((t) => t.edits.map((e) => ({ name: e.name, input: e.input }))),
      edits = new Set(every.map((e) => e.name))
    const shapes: readonly Schema.Codec<unknown, unknown>[] = [
        ...Object.values(actions).flatMap((a): readonly Schema.Codec<unknown, unknown>[] => [a.input, a.reply]),
        ...every.map((e) => e.input),
      ],
      fields = new Set(shapes.flatMap((s) => fieldsOf(jsonSchema(s))))
    const choices = new Set(
        (SchemaAST.resolveDescription(actions.decide.input.fields.decisions.value.fields.choice.ast) ?? '').split(
          /\W+/,
        ),
      ),
      states = new Set(['calculated', 'may_be_old', 'out_of_date', 'missing']),
      known = (word: string): boolean =>
        word in actions ||
        fields.has(word) ||
        edits.has(word) ||
        states.has(word) ||
        choices.has(word) ||
        word.startsWith('g1-')
    const unknown = codeIn(await skill()).filter((said) => {
      const name = /^([a-zA-Z0-9_-]+)(?:: (?:"[a-z_]+"|true))?$/.exec(said)
      return name === null || !known(name[1] ?? '')
    })
    expect(unknown).toEqual([])
  })
  it('T01 asks fetch only for parts that it has', async () => {
    const asked = [...(await skill()).matchAll(/`what: "([a-z]+)"`/g)].map((m) => m[1]),
      parts =
        Schema.decodeUnknownSync(Field)(
          Schema.decodeUnknownSync(Field)(jsonSchema(actions.fetch.input)).properties?.['what'],
        ).enum ?? []
    expect(asked.length).toBeGreaterThan(4)
    expect(asked.filter((part) => part === undefined || !parts.includes(part))).toEqual([])
  })
})
