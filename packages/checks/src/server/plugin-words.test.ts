import { readFile } from 'node:fs/promises'
import { actions } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { z } from 'zod'

const Field = z.looseObject({ properties: z.record(z.string(), z.unknown()).optional(), enum: z.array(z.string()).optional() })
const codeIn = (text: string): readonly string[] => [...text.matchAll(/`([^`]+)`/g)].map((m) => m[1] ?? '')
async function skill(): Promise<string> { return readFile(new URL('../../../../plugin/skills/office/SKILL.md', import.meta.url), 'utf8') }

describe('what the plugin tells Claude', () => {
  it('T01 names only actions, edits, inputs and replies that exist', async () => {
    const shapes = Object.values(actions).flatMap((a) => [z.toJSONSchema(a.input, { unrepresentable: 'any' }), z.toJSONSchema(a.reply, { unrepresentable: 'any' })]).map((s) => Field.parse(s))
    const fields = new Set(shapes.flatMap((s) => Object.keys(s.properties ?? {}))), edits = new Set([sheet, deck, doc].flatMap((t) => t.edits.map((e) => e.name)))
    const { shape } = actions.decide.input.shape.decisions.element, choices = new Set([...Object.keys(shape), ...(shape.choice.description ?? '').split(/\W+/)]), states = new Set(['calculated', 'may_be_old', 'out_of_date', 'missing']), known = (word: string): boolean => word in actions || fields.has(word) || edits.has(word) || states.has(word) || choices.has(word) || word.startsWith('g1-')
    const unknown = codeIn(await skill()).filter((said) => { const name = /^([a-zA-Z0-9_-]+)(?:: "([a-z]+)")?$/.exec(said); return name === null || !known(name[1] ?? '') })
    expect(unknown).toEqual([])
  })
  it('T01 asks fetch only for parts that it has', async () => {
    const asked = [...(await skill()).matchAll(/`what: "([a-z]+)"`/g)].map((m) => m[1]), parts = Field.parse(Field.parse(z.toJSONSchema(actions.fetch.input, { unrepresentable: 'any' })).properties?.['what']).enum ?? []
    expect(asked.length).toBeGreaterThan(4)
    expect(asked.filter((part) => part === undefined || !parts.includes(part))).toEqual([])
  })
})
