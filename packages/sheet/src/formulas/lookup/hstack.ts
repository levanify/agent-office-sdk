import { largest } from '../../model/extremes.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { failures } from '../../values/value.ts'

export const hstack = defineFunction({
  name: 'HSTACK', takes: ['array*'], least: 1, gives: 'block', errors: 'swallowed',
  calculate: (desk, blocks) => {
    const rows = largest(blocks.map((b) => b.rows), 0), owners = blocks.flatMap((block) => Array.from({ length: block.columns }, (_, column) => ({ block, column })))
    return made(desk, rows, owners.length, (r, c) => { const owner = owners[c]; return owner === undefined || r >= owner.block.rows ? failures.missing : owner.block.at(r, owner.column) })
  },
})
